use laravel::http::client;

/// Invalid Microsoft Graph settings, found when a transport or [`GraphClient`](crate::GraphClient)
/// is created. Messages never contain a secret, a key or a passphrase.
#[derive(Debug, Clone, PartialEq, Eq, thiserror::Error)]
#[non_exhaustive]
pub enum ConfigError {
    /// `tenant_id` is empty.
    #[error("the Microsoft Graph tenant ID is empty; set `MICROSOFT_GRAPH_TENANT_ID`")]
    MissingTenantId,
    /// `client_id` is empty.
    #[error("the Microsoft Graph client ID is empty; set `MICROSOFT_GRAPH_CLIENT_ID`")]
    MissingClientId,
    /// Neither a client secret nor a client certificate is configured.
    #[error(
        "the Microsoft Graph app needs a client secret or a client certificate; set `MICROSOFT_GRAPH_CLIENT_SECRET` or `MICROSOFT_GRAPH_CERTIFICATE`"
    )]
    MissingCredentials,
    /// A certificate is configured without its private key.
    #[error(
        "the Microsoft Graph client certificate has no private key; set `MICROSOFT_GRAPH_PRIVATE_KEY`"
    )]
    MissingPrivateKey,
    /// The certificate or the private key can't be read or parsed.
    #[error("{0}")]
    InvalidCredentials(&'static str),
}

/// A Microsoft Graph request that the client refuses to send, or a response it can't use.
#[derive(Debug, thiserror::Error)]
#[non_exhaustive]
pub enum GraphError {
    /// A path segment is empty, `.` or `..`.
    #[error("Microsoft Graph path segments must not be empty, \".\" or \"..\"")]
    InvalidPathSegment,
    /// An absolute URL outside the Microsoft Graph API, which would receive the access token.
    #[error(
        "refusing to send the Microsoft Graph access token to a URL outside https://graph.microsoft.com/v1.0"
    )]
    UntrustedLink,
    /// A successful response without a field the client needs.
    #[error("the Microsoft Graph response has no `{0}`")]
    InvalidResponse(&'static str),
    /// Creating a draft for a large mail returned 403. That path needs the `Mail.ReadWrite`
    /// application permission in addition to `Mail.Send`.
    #[error(
        "mail larger than about 3 MB is sent through a draft, which needs the Microsoft Graph application permission `Mail.ReadWrite`; grant it to the app registration and give admin consent"
    )]
    MissingMailReadWritePermission(#[source] client::Error),
}

/// The test-mail command can't use the selected mailer.
#[derive(Debug, thiserror::Error)]
#[error("mailer `{name}` must be configured with the microsoft-graph driver")]
pub struct InvalidMailer {
    /// The missing or non-Microsoft Graph mailer the command selected.
    pub name: String,
}
