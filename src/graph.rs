use std::{
    fmt::{self, Write as _},
    sync::{LazyLock, Mutex},
};

use laravel::{
    http::{
        Method,
        client::{Client, PendingRequest},
    },
    time::Timestamp,
};
use serde_json::Value;

use crate::{ConfigError, GraphError, MicrosoftGraph, credentials::Credentials};

/// The Microsoft Graph API every request goes to.
pub const BASE_URL: &str = "https://graph.microsoft.com/v1.0";

/// Seconds a token is renewed before it expires.
const EXPIRATION_BUFFER: i64 = 60;

/// Follows no redirects, so the access token only ever reaches the host it was sent to.
pub(crate) static CLIENT: LazyLock<Client> = LazyLock::new(Client::for_provider);

/// An authenticated Microsoft Graph client for the app registration.
///
/// It requests an access token with the client credentials grant and keeps it until shortly
/// before it expires. It only sends the token to [`BASE_URL`].
pub struct GraphClient {
    tenant_id: String,
    client_id: String,
    credentials: Credentials,
    token: Mutex<Option<(String, Timestamp)>>,
}

impl GraphClient {
    /// Create a client without contacting Microsoft.
    ///
    /// # Errors
    ///
    /// Returns a [`ConfigError`] for missing IDs or credentials, or an unreadable certificate.
    pub fn new(settings: &MicrosoftGraph) -> Result<Self, ConfigError> {
        if settings.tenant_id.is_empty() {
            return Err(ConfigError::MissingTenantId);
        }
        if settings.client_id.is_empty() {
            return Err(ConfigError::MissingClientId);
        }

        Ok(Self {
            tenant_id: settings.tenant_id.clone(),
            client_id: settings.client_id.clone(),
            credentials: Credentials::new(settings)?,
            token: Mutex::new(None),
        })
    }

    /// Start an authenticated request to a path such as one [`path`](Self::path) builds, or to an
    /// absolute Graph URL such as an `@odata.nextLink`.
    ///
    /// # Errors
    ///
    /// Fails with [`GraphError::UntrustedLink`] for any other absolute URL, or when no access
    /// token can be obtained.
    pub async fn request(
        &self,
        method: Method,
        path_or_url: &str,
    ) -> laravel::Result<PendingRequest> {
        let url = if path_or_url.starts_with('/') {
            format!("{BASE_URL}{path_or_url}")
        } else if path_or_url.starts_with(&format!("{BASE_URL}/")) {
            path_or_url.to_owned()
        } else {
            return Err(laravel::Error::new(500, GraphError::UntrustedLink));
        };

        Ok(CLIENT
            .request(method, url)
            .token(self.access_token().await?))
    }

    /// Build a Graph path from segments, percent-encoding each one, as in
    /// `/users/support@example.com/messages`.
    ///
    /// # Errors
    ///
    /// Fails with [`GraphError::InvalidPathSegment`] for an empty, `.` or `..` segment.
    pub fn path<S: AsRef<str>>(
        segments: impl IntoIterator<Item = S>,
    ) -> Result<String, GraphError> {
        let mut path = String::new();
        for segment in segments {
            let segment = segment.as_ref();
            if matches!(segment, "" | "." | "..") {
                return Err(GraphError::InvalidPathSegment);
            }
            path.push('/');
            for byte in segment.bytes() {
                if byte.is_ascii_alphanumeric() || b"-_.~@".contains(&byte) {
                    path.push(char::from(byte));
                } else {
                    let _ = write!(path, "%{byte:02X}");
                }
            }
        }
        Ok(path)
    }

    async fn access_token(&self) -> laravel::Result<String> {
        if let Some((token, expires)) = &*self.token.lock().expect("token lock")
            && laravel::now().timestamp() < *expires
        {
            return Ok(token.clone());
        }

        let endpoint = format!(
            "https://login.microsoftonline.com{}/oauth2/v2.0/token",
            Self::path([&self.tenant_id]).map_err(|error| laravel::Error::new(500, error))?
        );
        let mut form = vec![
            ("grant_type", "client_credentials".to_owned()),
            ("client_id", self.client_id.clone()),
            ("scope", "https://graph.microsoft.com/.default".to_owned()),
        ];
        form.extend(self.credentials.token_fields(&self.client_id, &endpoint)?);

        let response = CLIENT
            .post(&endpoint)
            .form(form)
            .ensure_successful()
            .send()
            .await
            .map_err(|error| {
                laravel::Error::new(500, error)
                    .context("couldn't get a Microsoft Graph access token")
            })?;

        let token: Value = response.json()?;
        let access_token = field(&token, "access_token")?;
        let lifetime = (token["expires_in"].as_i64().unwrap_or(3600) - EXPIRATION_BUFFER)
            .max(EXPIRATION_BUFFER);
        let expires =
            laravel::now().timestamp() + laravel::time::SignedDuration::from_secs(lifetime);
        *self.token.lock().expect("token lock") = Some((access_token.clone(), expires));

        Ok(access_token)
    }
}

impl fmt::Debug for GraphClient {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        f.debug_struct("GraphClient")
            .field("tenant_id", &self.tenant_id)
            .field("client_id", &self.client_id)
            .finish_non_exhaustive()
    }
}

/// A string field of a successful Graph response.
pub(crate) fn field(response: &Value, name: &'static str) -> laravel::Result<String> {
    response[name]
        .as_str()
        .map(str::to_owned)
        .ok_or_else(|| laravel::Error::new(500, GraphError::InvalidResponse(name)))
}
