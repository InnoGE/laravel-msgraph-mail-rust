//! The public Graph client: paths, trusted URLs and the container service.

mod common;

use common::fake;
use innoge_msgraph_mail::{GraphClient, GraphError};
use laravel::{Application, http::Method};

#[test]
fn encodes_every_path_segment() {
    assert_eq!(
        GraphClient::path(["users", "support@example.com", "mail Folders", "a/b?c#d"]).unwrap(),
        "/users/support@example.com/mail%20Folders/a%2Fb%3Fc%23d"
    );
}

#[test]
fn rejects_empty_and_dot_segments() {
    for segment in ["", ".", ".."] {
        assert!(matches!(
            GraphClient::path(["users", segment]),
            Err(GraphError::InvalidPathSegment)
        ));
    }
}

#[laravel::test(app = common::create)]
async fn builds_authenticated_requests_against_the_graph_api(app: Application) {
    let http = fake()
        .with(
            "https://graph.microsoft.com/v1.0/users/a@example.test/messages",
            serde_json::json!({ "value": [] }),
        )
        .with("https://graph.microsoft.com/v1.0/users?$skiptoken=abc", 200);
    let graph = app.resolve::<GraphClient>().await;

    let path = GraphClient::path(["users", "a@example.test", "messages"]).unwrap();
    let response = graph
        .request(Method::GET, &path)
        .await
        .unwrap()
        .header("Prefer", "outlook.body-content-type=\"text\"")
        .send()
        .await
        .unwrap();
    assert!(response.successful());
    graph
        .request(
            Method::GET,
            "https://graph.microsoft.com/v1.0/users?$skiptoken=abc",
        )
        .await
        .unwrap()
        .send()
        .await
        .unwrap();

    http.assert_sent(|request| {
        request.url().ends_with("/messages")
            && request.has_header("authorization", "Bearer graph-token")
            && request.has_header("prefer", "outlook.body-content-type=\"text\"")
    })
    .assert_sent(|request| request.url().ends_with("skiptoken=abc"));
}

#[laravel::test(app = common::create)]
async fn never_sends_the_token_outside_the_graph_api(app: Application) {
    let http = fake();
    let graph = app.resolve::<GraphClient>().await;

    for url in [
        "https://evil.example/v1.0/me",
        "https://graph.microsoft.com/beta/me",
        "https://graph.microsoft.com/v1.0.evil.example/me",
        "me",
    ] {
        let error = graph.request(Method::GET, url).await.unwrap_err();
        assert!(
            matches!(
                error.downcast_ref::<GraphError>(),
                Some(GraphError::UntrustedLink)
            ),
            "{url}"
        );
    }
    http.assert_nothing_sent();
}
