//! Shared application and HTTP fakes for the integration tests.
#![allow(dead_code)]

use innoge_msgraph_mail::service_provider;
use laravel::{
    Application,
    foundation::ApplicationBuilder,
    http::client::{self, HttpFake, Request},
};
use serde_json::{Value, json};

pub const TOKEN_URL: &str = "https://login.microsoftonline.com/tenant-id/oauth2/v2.0/token";
pub const SEND_URL: &str = "https://graph.microsoft.com/v1.0/users/sender@example.test/sendMail";

pub fn configure() -> ApplicationBuilder {
    Application::configure()
        .for_testing(env!("CARGO_MANIFEST_DIR"))
        .with_envs([
            ("MAIL_MAILER", "microsoft-graph"),
            ("MAIL_FROM_ADDRESS", "sender@example.test"),
            ("MICROSOFT_GRAPH_TENANT_ID", "tenant-id"),
            ("MICROSOFT_GRAPH_CLIENT_ID", "client-id"),
            ("MICROSOFT_GRAPH_CLIENT_SECRET", "client-secret"),
        ])
        .with_providers(|providers| {
            providers.add(service_provider());
        })
}

pub fn create() -> Application {
    configure().create()
}

/// Forbid stray requests and answer the token endpoint. Register Graph responses after it.
pub fn fake() -> HttpFake {
    client::fake().prevent_stray_requests().with(
        TOKEN_URL,
        json!({ "access_token": "graph-token", "expires_in": 3600 }),
    )
}

pub fn fixture(name: &str) -> String {
    format!("{}/tests/fixtures/{name}", env!("CARGO_MANIFEST_DIR"))
}

pub fn json(request: &Request) -> Value {
    request.json().unwrap_or_default()
}

pub fn is_token_request(request: &Request) -> bool {
    request.url() == TOKEN_URL
}
