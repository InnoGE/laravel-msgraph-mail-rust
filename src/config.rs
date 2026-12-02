use std::fmt;

use laravel::config::{Env, mail::MailerConfig};

/// The Entra app a mailer or [`GraphClient`](crate::GraphClient) authenticates as.
///
/// Settings are checked when the transport is created on the mailer's first send.
#[derive(Clone, Default)]
pub struct MicrosoftGraph {
    pub(crate) tenant_id: String,
    pub(crate) client_id: String,
    pub(crate) client_secret: Option<String>,
    pub(crate) certificate: Option<String>,
    pub(crate) private_key: Option<String>,
    pub(crate) passphrase: Option<String>,
    pub(crate) save_to_sent_items: bool,
}

impl MicrosoftGraph {
    /// The Directory (tenant) ID and the Application (client) ID of the app registration.
    pub fn new(tenant_id: impl Into<String>, client_id: impl Into<String>) -> Self {
        Self {
            tenant_id: tenant_id.into(),
            client_id: client_id.into(),
            ..Self::default()
        }
    }

    /// Read `MICROSOFT_GRAPH_TENANT_ID`, `MICROSOFT_GRAPH_CLIENT_ID`,
    /// `MICROSOFT_GRAPH_CLIENT_SECRET`, `MICROSOFT_GRAPH_CERTIFICATE`,
    /// `MICROSOFT_GRAPH_PRIVATE_KEY`, `MICROSOFT_GRAPH_KEY_PASSPHRASE` and
    /// `MAIL_SAVE_TO_SENT_ITEMS` through the framework environment.
    pub fn from_env(env: &Env) -> Self {
        let text = |key| env.get::<String>(key).filter(|value| !value.is_empty());
        Self {
            tenant_id: text("MICROSOFT_GRAPH_TENANT_ID").unwrap_or_default(),
            client_id: text("MICROSOFT_GRAPH_CLIENT_ID").unwrap_or_default(),
            client_secret: text("MICROSOFT_GRAPH_CLIENT_SECRET"),
            certificate: text("MICROSOFT_GRAPH_CERTIFICATE"),
            private_key: text("MICROSOFT_GRAPH_PRIVATE_KEY"),
            passphrase: text("MICROSOFT_GRAPH_KEY_PASSPHRASE"),
            save_to_sent_items: env.get("MAIL_SAVE_TO_SENT_ITEMS").unwrap_or(false),
        }
    }

    /// Authenticate with a client secret of the app registration.
    #[must_use]
    pub fn client_secret(mut self, secret: impl Into<String>) -> Self {
        self.client_secret = Some(secret.into());
        self
    }

    /// Authenticate with a certificate uploaded to the app registration and its private key,
    /// each as PEM content or a local file path. A certificate takes precedence over a secret.
    #[must_use]
    pub fn client_certificate(
        mut self,
        certificate: impl Into<String>,
        private_key: impl Into<String>,
    ) -> Self {
        self.certificate = Some(certificate.into());
        self.private_key = Some(private_key.into());
        self
    }

    /// The passphrase of an encrypted private key (`BEGIN ENCRYPTED PRIVATE KEY`).
    #[must_use]
    pub fn passphrase(mut self, passphrase: impl Into<String>) -> Self {
        self.passphrase = Some(passphrase.into());
        self
    }

    /// Whether sent mail is kept in the sender's "Sent Items" folder. Defaults to `false`;
    /// a message may override it with [`SaveToSentItems`](crate::SaveToSentItems).
    #[must_use]
    pub const fn save_to_sent_items(mut self, save: bool) -> Self {
        self.save_to_sent_items = save;
        self
    }
}

impl fmt::Debug for MicrosoftGraph {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        let redacted = |value: &Option<String>| value.as_ref().map(|_| "[redacted]");
        f.debug_struct("MicrosoftGraph")
            .field("tenant_id", &self.tenant_id)
            .field("client_id", &self.client_id)
            .field("client_secret", &redacted(&self.client_secret))
            .field("certificate", &self.certificate.is_some())
            .field("private_key", &redacted(&self.private_key))
            .field("passphrase", &redacted(&self.passphrase))
            .field("save_to_sent_items", &self.save_to_sent_items)
            .finish()
    }
}

impl From<MicrosoftGraph> for MailerConfig {
    fn from(settings: MicrosoftGraph) -> Self {
        MailerConfig::custom(crate::DRIVER)
            .settings(settings)
            .into()
    }
}
