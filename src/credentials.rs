//! Client credentials for the OAuth 2.0 client credentials grant: a secret, or a certificate
//! that signs a client assertion.

use base64::{
    Engine,
    engine::general_purpose::{STANDARD, URL_SAFE_NO_PAD},
};
use ring::{
    digest,
    rand::SystemRandom,
    signature::{RSA_PKCS1_SHA256, RsaKeyPair},
};
use serde_json::json;

use crate::{ConfigError, MicrosoftGraph};

const ASSERTION_TYPE: &str = "urn:ietf:params:oauth:client-assertion-type:jwt-bearer";

pub(crate) enum Credentials {
    Secret(String),
    Certificate {
        thumbprint: String,
        key: Box<RsaKeyPair>,
    },
}

impl Credentials {
    pub(crate) fn new(settings: &MicrosoftGraph) -> Result<Self, ConfigError> {
        let Some(certificate) = &settings.certificate else {
            return match &settings.client_secret {
                Some(secret) => Ok(Self::Secret(secret.clone())),
                None => Err(ConfigError::MissingCredentials),
            };
        };
        let private_key = settings
            .private_key
            .as_deref()
            .ok_or(ConfigError::MissingPrivateKey)?;

        let certificate = load(
            certificate,
            "the client certificate is neither PEM content nor a readable local file",
        )?;
        let der = pem(&certificate, "CERTIFICATE").ok_or(ConfigError::InvalidCredentials(
            "the client certificate is not a PEM encoded certificate",
        ))?;
        let thumbprint =
            URL_SAFE_NO_PAD.encode(digest::digest(&digest::SHA1_FOR_LEGACY_USE_ONLY, &der));

        let private_key = load(
            private_key,
            "the client private key is neither PEM content nor a readable local file",
        )?;
        let unreadable = ConfigError::InvalidCredentials(
            "the client certificate private key is not readable (wrong passphrase or malformed PEM)",
        );
        let key = if let Some(der) = pem(&private_key, "ENCRYPTED PRIVATE KEY") {
            let passphrase = settings.passphrase.as_deref().unwrap_or_default();
            let document = pkcs8::EncryptedPrivateKeyInfoRef::try_from(der.as_slice())
                .and_then(|info| info.decrypt(passphrase))
                .map_err(|_| unreadable.clone())?;
            RsaKeyPair::from_pkcs8(document.as_bytes())
        } else if let Some(der) = pem(&private_key, "PRIVATE KEY") {
            RsaKeyPair::from_pkcs8(&der)
        } else if let Some(der) = pem(&private_key, "RSA PRIVATE KEY") {
            RsaKeyPair::from_der(&der)
        } else {
            return Err(unreadable);
        }
        .map_err(|_| unreadable)?;

        Ok(Self::Certificate {
            thumbprint,
            key: Box::new(key),
        })
    }

    /// The form fields that authenticate a token request to `endpoint`.
    pub(crate) fn token_fields(
        &self,
        client_id: &str,
        endpoint: &str,
    ) -> laravel::Result<Vec<(&'static str, String)>> {
        let (thumbprint, key) = match self {
            Self::Secret(secret) => return Ok(vec![("client_secret", secret.clone())]),
            Self::Certificate { thumbprint, key } => (thumbprint, key),
        };
        let now = laravel::now().timestamp().as_second();
        let encode = |value: serde_json::Value| URL_SAFE_NO_PAD.encode(value.to_string());
        let input = format!(
            "{}.{}",
            encode(json!({ "alg": "RS256", "typ": "JWT", "x5t": thumbprint })),
            encode(json!({
                "aud": endpoint,
                "iss": client_id,
                "sub": client_id,
                "jti": laravel::str::uuid().to_string(),
                "nbf": now - 60,
                "iat": now - 60,
                "exp": now + 600,
            })),
        );
        let mut signature = vec![0; key.public().modulus_len()];
        key.sign(
            &RSA_PKCS1_SHA256,
            &SystemRandom::new(),
            input.as_bytes(),
            &mut signature,
        )
        .map_err(|_| laravel::Error::msg("signing the Microsoft Graph client assertion failed"))?;

        Ok(vec![
            ("client_assertion_type", ASSERTION_TYPE.to_owned()),
            (
                "client_assertion",
                format!("{input}.{}", URL_SAFE_NO_PAD.encode(signature)),
            ),
        ])
    }
}

/// PEM content as given, or the contents of a local file. URLs are never fetched.
fn load(value: &str, error: &'static str) -> Result<String, ConfigError> {
    if value.contains("-----BEGIN") {
        return Ok(value.to_owned());
    }
    if value.contains("://") {
        return Err(ConfigError::InvalidCredentials(error));
    }
    std::fs::read_to_string(value).map_err(|_| ConfigError::InvalidCredentials(error))
}

/// The DER bytes of the first PEM block with this exact label.
fn pem(contents: &str, label: &str) -> Option<Vec<u8>> {
    let begin = format!("-----BEGIN {label}-----");
    let (_, rest) = contents.split_once(&begin)?;
    let (body, _) = rest.split_once(&format!("-----END {label}-----"))?;
    let body: String = body.chars().filter(|char| !char.is_whitespace()).collect();
    STANDARD.decode(body).ok().filter(|der| !der.is_empty())
}
