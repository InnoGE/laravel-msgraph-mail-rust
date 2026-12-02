//! Client secret and certificate authentication, and settings that fail before any request.

mod common;

use std::collections::HashMap;

use base64::{Engine, engine::general_purpose::URL_SAFE_NO_PAD};
use common::{SEND_URL, TOKEN_URL, fake, fixture};
use innoge_msgraph_mail::{ConfigError, GraphClient, MicrosoftGraph};
use laravel::{
    http::client::Request,
    mail::{self, Message},
};
use ring::signature::{RSA_PKCS1_2048_8192_SHA256, RsaKeyPair, UnparsedPublicKey};
use serde_json::Value;

fn form(request: &Request) -> HashMap<String, String> {
    serde_urlencoded::from_bytes(request.body()).unwrap()
}

/// Check the client assertion's claims and verify its signature with the fixture key.
fn assert_valid_assertion(request: &Request) {
    let form = form(request);
    assert_eq!(
        form["client_assertion_type"],
        "urn:ietf:params:oauth:client-assertion-type:jwt-bearer"
    );
    assert!(!form.contains_key("client_secret"));

    let parts: Vec<&str> = form["client_assertion"].split('.').collect();
    let decode = |part: &str| {
        serde_json::from_slice::<Value>(&URL_SAFE_NO_PAD.decode(part).unwrap()).unwrap()
    };
    let (header, claims) = (decode(parts[0]), decode(parts[1]));
    assert_eq!(header["alg"], "RS256");
    assert_eq!(
        header["x5t"].as_str().map(str::len),
        Some(27),
        "base64url SHA-1 thumbprint"
    );
    assert_eq!(claims["aud"], TOKEN_URL);
    assert_eq!(claims["iss"], "client-id");
    assert_eq!(claims["sub"], "client-id");
    assert_eq!(
        claims["exp"].as_i64().unwrap() - claims["iat"].as_i64().unwrap(),
        660
    );

    let pem = std::fs::read_to_string(fixture("test-private-key.pem")).unwrap();
    let der = base64::engine::general_purpose::STANDARD
        .decode(
            pem.lines()
                .filter(|line| !line.starts_with("-----"))
                .collect::<String>(),
        )
        .unwrap();
    let public = RsaKeyPair::from_pkcs8(&der)
        .unwrap()
        .public()
        .as_ref()
        .to_vec();
    UnparsedPublicKey::new(&RSA_PKCS1_2048_8192_SHA256, public)
        .verify(
            format!("{}.{}", parts[0], parts[1]).as_bytes(),
            &URL_SAFE_NO_PAD.decode(parts[2]).unwrap(),
        )
        .expect("the assertion is signed with the private key");
}

async fn send_with(envs: &[(&'static str, String)]) -> laravel::Result<laravel::mail::SentMessage> {
    let mut builder = common::configure();
    for (key, value) in envs {
        builder = builder.with_env(*key, value.as_str());
    }
    builder
        .create()
        .scope(async || {
            let http = fake().with(SEND_URL, 202);
            let sent = mail::to("reader@example.test")
                .send(Message::new().text("Hi"))
                .await;
            if sent.is_ok() {
                let token = http
                    .sent()
                    .into_iter()
                    .find(common::is_token_request)
                    .unwrap();
                assert_valid_assertion(&token);
            }
            sent
        })
        .await
}

#[laravel::test]
async fn authenticates_with_a_certificate_from_file_paths() {
    send_with(&[
        (
            "MICROSOFT_GRAPH_CERTIFICATE",
            fixture("test-certificate.pem"),
        ),
        (
            "MICROSOFT_GRAPH_PRIVATE_KEY",
            fixture("test-private-key.pem"),
        ),
    ])
    .await
    .unwrap();
}

#[laravel::test]
async fn authenticates_with_inline_pem_content_and_prefers_it_over_the_secret() {
    let read = |name| std::fs::read_to_string(fixture(name)).unwrap();
    send_with(&[
        ("MICROSOFT_GRAPH_CERTIFICATE", read("test-certificate.pem")),
        ("MICROSOFT_GRAPH_PRIVATE_KEY", read("test-private-key.pem")),
    ])
    .await
    .unwrap();
}

#[laravel::test]
async fn authenticates_with_an_encrypted_private_key_and_passphrase() {
    let app = common::create();
    app.scope(async || {
        // The encrypted fixture key is a different key, so only check the token request is signed.
        let http = fake().with("https://graph.microsoft.com/v1.0/me", 200);
        let settings = MicrosoftGraph::new("tenant-id", "client-id")
            .client_certificate(
                fixture("test-certificate-encrypted.pem"),
                fixture("test-private-key-encrypted.pem"),
            )
            .passphrase("fixture-passphrase");
        let graph = GraphClient::new(&settings).unwrap();
        graph
            .request(laravel::http::Method::GET, "/me")
            .await
            .unwrap()
            .send()
            .await
            .unwrap();

        http.assert_sent(|request| {
            common::is_token_request(request) && form(request).contains_key("client_assertion")
        });
    })
    .await;
}

#[test]
fn rejects_a_wrong_passphrase_without_echoing_it() {
    let settings = MicrosoftGraph::new("tenant-id", "client-id")
        .client_certificate(
            fixture("test-certificate-encrypted.pem"),
            fixture("test-private-key-encrypted.pem"),
        )
        .passphrase("wrong-passphrase");

    let error = GraphClient::new(&settings).unwrap_err();

    assert!(matches!(error, ConfigError::InvalidCredentials(_)));
    assert!(error.to_string().contains("wrong passphrase"));
    assert!(!error.to_string().contains("wrong-passphrase"));
}

#[test]
fn never_puts_a_misconfigured_key_into_the_error() {
    let key =
        "-----BEGIN PRIVATE KEY-----\nc2VjcmV0LWtleS1tYXRlcmlhbA==\n-----END PRIVATE KEY-----";
    let settings = MicrosoftGraph::new("tenant-id", "client-id")
        .client_certificate(fixture("test-certificate.pem"), key);

    let error = GraphClient::new(&settings).unwrap_err();

    assert!(matches!(error, ConfigError::InvalidCredentials(_)));
    assert!(!error.to_string().contains("c2VjcmV0"));
}

#[test]
fn rejects_an_invalid_certificate_and_urls() {
    let invalid = |certificate: &str| {
        GraphClient::new(
            &MicrosoftGraph::new("t", "c")
                .client_certificate(certificate, fixture("test-private-key.pem")),
        )
        .unwrap_err()
    };

    assert!(
        invalid("-----BEGIN CERTIFICATE-----\n!!!\n-----END CERTIFICATE-----")
            .to_string()
            .contains("not a PEM")
    );
    assert!(
        invalid("https://example.test/cert.pem")
            .to_string()
            .contains("neither PEM content")
    );
    assert!(
        invalid("/does/not/exist.pem")
            .to_string()
            .contains("neither PEM content")
    );
}

#[test]
fn requires_ids_and_credentials() {
    let error = |settings: MicrosoftGraph| GraphClient::new(&settings).unwrap_err();

    assert_eq!(
        error(MicrosoftGraph::new("", "c").client_secret("s")),
        ConfigError::MissingTenantId
    );
    assert_eq!(
        error(MicrosoftGraph::new("t", "").client_secret("s")),
        ConfigError::MissingClientId
    );
    assert_eq!(
        error(MicrosoftGraph::new("t", "c")),
        ConfigError::MissingCredentials
    );
    let empty_key =
        MicrosoftGraph::new("t", "c").client_certificate(fixture("test-certificate.pem"), "");
    assert!(matches!(
        error(empty_key),
        ConfigError::InvalidCredentials(_)
    ));
}

#[laravel::test]
async fn uses_the_secret_when_certificate_variables_are_empty() {
    let app = common::configure()
        .with_envs([
            ("MICROSOFT_GRAPH_CERTIFICATE", ""),
            ("MICROSOFT_GRAPH_PRIVATE_KEY", ""),
        ])
        .create();
    app.scope(async || {
        let http = fake().with(SEND_URL, 202);
        mail::to("reader@example.test")
            .send(Message::new().text("Hi"))
            .await
            .unwrap();
        http.assert_sent(|request| {
            common::is_token_request(request) && form(request)["client_secret"] == "client-secret"
        });
    })
    .await;
}

#[laravel::test]
async fn a_missing_secret_fails_the_send_without_any_request() {
    let app = common::configure()
        .with_env("MICROSOFT_GRAPH_CLIENT_SECRET", "")
        .create();
    app.scope(async || {
        let http = fake();
        let error = mail::to("reader@example.test")
            .send(Message::new().text("Hi"))
            .await
            .unwrap_err();
        assert_eq!(
            error.downcast_ref::<ConfigError>(),
            Some(&ConfigError::MissingCredentials)
        );
        http.assert_nothing_sent();
    })
    .await;
}

#[laravel::test]
async fn a_certificate_without_a_private_key_fails_the_send() {
    let app = common::configure()
        .with_env(
            "MICROSOFT_GRAPH_CERTIFICATE",
            fixture("test-certificate.pem"),
        )
        .create();
    app.scope(async || {
        let error = mail::to("reader@example.test")
            .send(Message::new().text("Hi"))
            .await
            .unwrap_err();
        assert_eq!(
            error.downcast_ref::<ConfigError>(),
            Some(&ConfigError::MissingPrivateKey)
        );
    })
    .await;
}

#[test]
fn debug_output_redacts_credentials() {
    let settings = MicrosoftGraph::new("tenant-id", "client-id")
        .client_secret("super-secret")
        .client_certificate("cert", "private-key-material")
        .passphrase("pass-phrase");

    let debug = format!("{settings:?}");

    assert!(debug.contains("tenant-id"));
    for secret in ["super-secret", "private-key-material", "pass-phrase"] {
        assert!(!debug.contains(secret), "{debug}");
    }
}
