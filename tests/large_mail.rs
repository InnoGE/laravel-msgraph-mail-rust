//! Mail above the `sendMail` limit goes through a draft and upload sessions.

mod common;

use common::{fake, json};
use innoge_msgraph_mail::{GraphError, SaveToSentItems};
use laravel::{
    http::{Method, client},
    mail::{self, Attachment, Message},
};
use serde_json::json;

const MESSAGES: &str = "https://graph.microsoft.com/v1.0/users/sender@example.test/messages";
const SENT_ITEMS: &str =
    "https://graph.microsoft.com/v1.0/users/sender@example.test/mailFolders/sentitems/messages";
const DRAFT: &str = "https://graph.microsoft.com/v1.0/users/sender@example.test/messages/draft-id";
const UPLOAD: &str = "https://outlook.office.com/api/v2.0/upload-session";

fn large_message() -> Message {
    Message::new()
        .subject("Report")
        .html("<p>Attached</p>")
        .header("X-Report", "monthly")
        .attach(Attachment::from_bytes(vec![b'a'; 3_500_000], "report.pdf"))
        .attach(Attachment::from_bytes(b"small".to_vec(), "notes.txt"))
}

fn draft_fake() -> client::HttpFake {
    fake()
        .with(
            &format!("{DRAFT}/attachments/createUploadSession"),
            json!({ "uploadUrl": UPLOAD }),
        )
        .with(UPLOAD, 200)
        .with(&format!("{DRAFT}/*"), 202)
        .with(
            &format!("{SENT_ITEMS}?*"),
            json!({ "value": [{ "id": "sent-id" }] }),
        )
        // What a mailbox-wide search would find first when the sender also received the mail.
        .with(
            &format!("{MESSAGES}?*"),
            json!({ "value": [{ "id": "inbox-copy" }] }),
        )
        .with(&format!("{MESSAGES}/sent-id/permanentDelete"), 204)
        .with(
            MESSAGES,
            json!({ "id": "draft-id", "internetMessageId": "<abc@example.test>" }),
        )
}

#[laravel::test(app = common::create)]
async fn sends_large_mail_through_a_draft_and_an_upload_session() {
    let http = draft_fake();

    mail::to("reader@example.test")
        .send(large_message())
        .await
        .unwrap();

    let sent = http.sent();
    let draft = sent
        .iter()
        .find(|request| request.url() == MESSAGES)
        .expect("a draft was created");
    let draft = json(draft);
    assert_eq!(draft["subject"], "Report");
    assert_eq!(
        draft["internetMessageHeaders"],
        json!([{ "name": "X-Report", "value": "monthly" }])
    );
    assert!(draft.get("attachments").is_none());

    http.assert_sent(|request| {
        request.url().ends_with("/createUploadSession")
            && json(request)["AttachmentItem"]
                == json!({ "attachmentType": "file", "name": "report.pdf", "size": 3_500_000, "contentType": "application/pdf", "isInline": false })
    });
    let chunks: Vec<_> = sent
        .iter()
        .filter(|request| request.url() == UPLOAD)
        .collect();
    assert_eq!(chunks.len(), 2);
    assert_eq!(
        chunks[0].header("content-range"),
        Some("bytes 0-3276799/3500000")
    );
    assert_eq!(
        chunks[1].header("content-range"),
        Some("bytes 3276800-3499999/3500000")
    );
    assert_eq!(chunks[0].body().len() + chunks[1].body().len(), 3_500_000);
    assert!(
        chunks
            .iter()
            .all(|chunk| chunk.method() == Method::PUT && chunk.header("authorization").is_none())
    );

    http.assert_sent(|request| {
        request.url() == format!("{DRAFT}/attachments") && json(request)["name"] == "notes.txt"
    })
    .assert_sent(|request| request.url() == format!("{DRAFT}/send"))
    .assert_sent(|request| {
        request.method() == Method::GET
            && request.url().starts_with(&format!("{SENT_ITEMS}?"))
            && request
                .url()
                .contains("internetMessageId+eq+%27%3Cabc%40example.test%3E%27")
    })
    .assert_sent(|request| request.url() == format!("{MESSAGES}/sent-id/permanentDelete"))
    .assert_not_sent(|request| {
        request.url().ends_with("sendMail") || request.url().contains("inbox-copy")
    });
}

#[laravel::test(app = common::create)]
async fn keeps_large_mail_in_sent_items_when_asked() {
    let http = draft_fake();

    mail::to("reader@example.test")
        .send(large_message().with(SaveToSentItems(true)))
        .await
        .unwrap();

    http.assert_sent(|request| request.url() == format!("{DRAFT}/send"))
        .assert_not_sent(|request| {
            request.method() == Method::GET || request.url().ends_with("permanentDelete")
        });
}

#[laravel::test(app = common::create)]
async fn keeps_using_send_mail_for_small_mail() {
    let http = fake().with(common::SEND_URL, 202);

    mail::to("reader@example.test")
        .send(
            Message::new()
                .text("Hi")
                .attach(Attachment::from_bytes(vec![b'a'; 1_000_000], "small.bin")),
        )
        .await
        .unwrap();

    http.assert_sent(|request| request.url() == common::SEND_URL)
        .assert_not_sent(|request| request.url() == MESSAGES);
}

#[laravel::test(app = common::create)]
async fn deletes_the_draft_when_an_upload_fails() {
    let http = fake()
        .with(
            &format!("{DRAFT}/attachments/createUploadSession"),
            json!({ "uploadUrl": UPLOAD }),
        )
        .with(UPLOAD, 500)
        .with(&format!("{DRAFT}/permanentDelete"), 204)
        .with(
            MESSAGES,
            json!({ "id": "draft-id", "internetMessageId": "<abc@example.test>" }),
        );

    let error = mail::to("reader@example.test")
        .send(large_message())
        .await
        .unwrap_err();

    assert!(
        error.to_string().contains("uploading an attachment"),
        "{error}"
    );
    http.assert_sent(|request| request.url() == format!("{DRAFT}/permanentDelete"))
        .assert_not_sent(|request| request.url() == format!("{DRAFT}/send"));
}

#[laravel::test(app = common::create)]
async fn explains_the_missing_mail_read_write_permission() {
    let _http = fake().with(MESSAGES, 403);

    let error = mail::to("reader@example.test")
        .send(large_message())
        .await
        .unwrap_err();

    assert!(matches!(
        error.downcast_ref::<GraphError>(),
        Some(GraphError::MissingMailReadWritePermission(_))
    ));
    assert!(error.to_string().contains("Mail.ReadWrite"), "{error}");
}
