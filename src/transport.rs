use base64::{Engine, engine::general_purpose::STANDARD};
use bytes::Bytes;
use laravel::{
    http::{
        Method,
        client::{Error as ClientError, PendingRequest, Response},
    },
    mail::{Address, Email, SentMessage, Transport},
    time::ToSpan,
};
use serde::{Deserialize, Serialize};
use serde_json::{Value, json};

use crate::{
    ConfigError, GraphClient, GraphError, MicrosoftGraph,
    graph::{CLIENT, field},
};

/// Microsoft Graph rejects `sendMail` requests larger than about 4 MB.
const SIMPLE_SEND_LIMIT: usize = 3_000_000;
/// Attachments above this size go through an upload session instead of a single request.
const LARGE_ATTACHMENT_SIZE: usize = 3_000_000;
/// A multiple of 320 KiB, as upload sessions require.
const UPLOAD_CHUNK_SIZE: usize = 3_276_800;
/// The framework's limit for all of an email's attachments together.
const ATTACHMENT_LIMIT: usize = 25 * 1024 * 1024;

/// Keep or drop one email's copy in "Sent Items", overriding the mailer's setting.
///
/// ```
/// use innoge_msgraph_mail::SaveToSentItems;
/// use laravel::mail::Message;
///
/// let message = Message::new().with(SaveToSentItems(true));
/// ```
#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
pub struct SaveToSentItems(pub bool);

impl laravel::mail::TransportOption for SaveToSentItems {
    const NAME: &'static str = "microsoft-graph.save_to_sent_items";
}

/// Sends email through the Microsoft Graph API as the mailbox in the email's `from` address.
#[derive(Debug)]
pub struct MicrosoftGraphTransport {
    graph: GraphClient,
    save_to_sent_items: bool,
}

struct Attachment {
    name: String,
    content_type: String,
    content_id: Option<String>,
    bytes: Bytes,
}

impl Attachment {
    fn file(&self) -> Value {
        json!({
            "@odata.type": "#microsoft.graph.fileAttachment",
            "name": self.name,
            "contentType": self.content_type,
            "contentBytes": STANDARD.encode(&self.bytes),
            "contentId": self.content_id,
            "isInline": self.content_id.is_some(),
        })
    }
}

impl MicrosoftGraphTransport {
    /// Build a transport without contacting Microsoft.
    ///
    /// # Errors
    ///
    /// Returns a [`ConfigError`] for missing IDs or credentials, or an unreadable certificate.
    pub fn new(settings: &MicrosoftGraph) -> Result<Self, ConfigError> {
        Ok(Self {
            graph: GraphClient::new(settings)?,
            save_to_sent_items: settings.save_to_sent_items,
        })
    }

    async fn call(
        &self,
        method: Method,
        from: &str,
        segments: &[&str],
    ) -> laravel::Result<PendingRequest> {
        let mut path = vec!["users", from];
        path.extend_from_slice(segments);
        let path = GraphClient::path(path).map_err(|error| laravel::Error::new(500, error))?;
        self.graph.request(method, &path).await
    }

    async fn send_via_draft(
        &self,
        from: &str,
        message: &Value,
        attachments: &[Attachment],
        save: bool,
    ) -> laravel::Result<SentMessage> {
        let draft = self
            .call(Method::POST, from, &["messages"])
            .await?
            .json(message)
            .ensure_successful()
            .send()
            .await
            .map_err(
                |error| match error.response().map(|response| response.status().as_u16()) {
                    Some(403) => {
                        laravel::Error::new(500, GraphError::MissingMailReadWritePermission(error))
                    }
                    _ => graph_error(error, "creating the draft"),
                },
            )?;

        let draft: Value = draft.json()?;
        let id = field(&draft, "id")?;
        let internet_message_id = field(&draft, "internetMessageId")?;

        if let Err(error) = self.complete_draft(from, &id, attachments).await {
            self.delete_quietly(from, &id).await;
            return Err(error);
        }
        if !save {
            self.remove_from_sent_items(from, &internet_message_id)
                .await;
        }

        Ok(SentMessage::new(internet_message_id))
    }

    async fn complete_draft(
        &self,
        from: &str,
        id: &str,
        attachments: &[Attachment],
    ) -> laravel::Result<()> {
        for attachment in attachments {
            if attachment.bytes.len() > LARGE_ATTACHMENT_SIZE {
                self.upload(from, id, attachment).await?;
            } else {
                send(
                    self.call(Method::POST, from, &["messages", id, "attachments"])
                        .await?
                        .json(attachment.file()),
                    "adding an attachment",
                )
                .await?;
            }
        }
        send(
            self.call(Method::POST, from, &["messages", id, "send"])
                .await?,
            "sending the draft",
        )
        .await?;

        Ok(())
    }

    async fn upload(&self, from: &str, id: &str, attachment: &Attachment) -> laravel::Result<()> {
        let total = attachment.bytes.len();
        let mut item = json!({
            "attachmentType": "file",
            "name": attachment.name,
            "size": total,
            "contentType": attachment.content_type,
            "isInline": attachment.content_id.is_some(),
        });
        if let Some(content_id) = &attachment.content_id {
            item["contentId"] = content_id.as_str().into();
        }
        let request = self
            .call(
                Method::POST,
                from,
                &["messages", id, "attachments", "createUploadSession"],
            )
            .await?;
        let session = send(
            request.json(json!({ "AttachmentItem": item })),
            "creating an upload session",
        )
        .await?;

        let url = field(&session.json()?, "uploadUrl")?;

        // The upload URL carries its own authorization, so the Graph access token is not sent.
        for start in (0..total).step_by(UPLOAD_CHUNK_SIZE) {
            let end = (start + UPLOAD_CHUNK_SIZE).min(total);
            let request = CLIENT
                .put(&url)
                .header(
                    "Content-Range",
                    format!("bytes {start}-{}/{total}", end - 1),
                )
                .body(
                    attachment.bytes.slice(start..end),
                    "application/octet-stream",
                );
            send(request, "uploading an attachment").await?;
        }

        Ok(())
    }

    /// Microsoft always keeps a sent draft in "Sent Items", so delete it once it shows up.
    async fn remove_from_sent_items(&self, from: &str, internet_message_id: &str) {
        for attempt in 0..5 {
            if attempt > 0 {
                laravel::task::sleep(2.seconds()).await;
            }
            match self.find_sent(from, internet_message_id).await {
                Ok(Some(id)) => return self.delete_quietly(from, &id).await,
                Ok(None) => {}
                Err(error) => {
                    tracing::warn!(%error, internet_message_id, "Failed to look up the sent Microsoft Graph message for deletion");
                    return;
                }
            }
        }
        tracing::warn!(
            internet_message_id,
            "Sent Microsoft Graph message did not appear in time; it remains in Sent Items"
        );
    }

    async fn find_sent(
        &self,
        from: &str,
        internet_message_id: &str,
    ) -> laravel::Result<Option<String>> {
        let filter = format!(
            "internetMessageId eq '{}'",
            internet_message_id.replace('\'', "''")
        );
        let request = self.call(Method::GET, from, &["messages"]).await?;
        let response = send(
            request.query([
                ("$filter", filter.as_str()),
                ("$select", "id,isDraft"),
                ("$top", "5"),
            ]),
            "finding the sent message",
        )
        .await?;

        let messages: Value = response.json()?;
        Ok(messages["value"]
            .as_array()
            .into_iter()
            .flatten()
            .find(|message| message["isDraft"] == false)
            .and_then(|message| message["id"].as_str().map(str::to_owned)))
    }

    async fn delete_quietly(&self, from: &str, id: &str) {
        let deleted = match self
            .call(Method::POST, from, &["messages", id, "permanentDelete"])
            .await
        {
            Ok(request) => send(request, "deleting the message").await.map(drop),
            Err(error) => Err(error),
        };
        if let Err(error) = deleted {
            tracing::warn!(%error, message_id = id, "Failed to delete Microsoft Graph message");
        }
    }
}

impl Transport for MicrosoftGraphTransport {
    async fn send(&self, email: &Email) -> laravel::Result<SentMessage> {
        let mut attachments = Vec::with_capacity(email.attachments().len());
        let mut remaining = ATTACHMENT_LIMIT;
        for attachment in email.attachments() {
            let bytes = attachment.bytes().await?;
            remaining = remaining.checked_sub(bytes.len()).ok_or_else(|| {
                laravel::Error::msg("the email's attachments are larger than 25 MiB together")
            })?;
            attachments.push(Attachment {
                name: attachment.file_name().to_owned(),
                content_type: attachment.mime_type().to_owned(),
                content_id: attachment.content_id().map(str::to_owned),
                bytes,
            });
        }

        let (content_type, content) = match (email.html(), email.text()) {
            (Some(html), _) => ("HTML", html),
            (None, text) => ("Text", text.unwrap_or_default()),
        };
        let mut message = json!({
            "subject": email.subject(),
            "body": { "contentType": content_type, "content": content },
            "from": address(email.from()),
            "toRecipients": addresses(email.to()),
            "ccRecipients": addresses(email.cc()),
            "bccRecipients": addresses(email.bcc()),
            "replyTo": addresses(email.reply_to()),
        });
        // Graph only accepts custom `X-` headers here.
        let headers: Vec<Value> = email
            .headers()
            .iter()
            .filter(|(name, _)| name.len() > 2 && name[..2].eq_ignore_ascii_case("x-"))
            .map(|(name, value)| json!({ "name": name, "value": value }))
            .collect();
        if !headers.is_empty() {
            message["internetMessageHeaders"] = headers.into();
        }

        let save = email
            .option::<SaveToSentItems>()?
            .map_or(self.save_to_sent_items, |option| option.0);
        let from = email.from().email();
        let estimated = message.to_string().len()
            + attachments
                .iter()
                .map(|attachment| attachment.bytes.len().div_ceil(3) * 4 + 200)
                .sum::<usize>();
        if estimated > SIMPLE_SEND_LIMIT {
            return self
                .send_via_draft(from, &message, &attachments, save)
                .await;
        }

        message["attachments"] = attachments.iter().map(Attachment::file).collect();
        let request = self.call(Method::POST, from, &["sendMail"]).await?;
        send(
            request.json(json!({ "message": message, "saveToSentItems": save })),
            "sending the email",
        )
        .await?;

        // `sendMail` answers 202 Accepted without a message ID.
        Ok(SentMessage::default())
    }
}

/// Send a request and fail on a non-2xx status, keeping the client error as the source so a
/// queued email can tell a rejection from an outage.
async fn send(request: PendingRequest, action: &str) -> laravel::Result<Response> {
    request
        .ensure_successful()
        .send()
        .await
        .map_err(|error| graph_error(error, action))
}

fn graph_error(error: ClientError, action: &str) -> laravel::Error {
    laravel::Error::new(500, error).context(format!("Microsoft Graph failed {action}"))
}

fn address(address: &Address) -> Value {
    match address.name() {
        Some(name) => json!({ "emailAddress": { "address": address.email(), "name": name } }),
        None => json!({ "emailAddress": { "address": address.email() } }),
    }
}

fn addresses(list: &[Address]) -> Vec<Value> {
    list.iter().map(address).collect()
}
