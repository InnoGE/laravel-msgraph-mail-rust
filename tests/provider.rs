//! The service provider's mailer, application overrides and the test-mail command.

mod common;

use common::{SEND_URL, fake, json};
use innoge_msgraph_mail::{GraphClient, MicrosoftGraph};
use laravel::{
    Application,
    http::Method,
    mail::{self, Message},
    testing::MakesConsoleRequests,
};

#[laravel::test]
async fn application_config_replaces_the_settings_of_the_mailer_and_the_graph_client() {
    let app = common::configure()
        .with_config(|config, _| {
            config.set(MicrosoftGraph::new("other-tenant", "client-id").client_secret("s"));
        })
        .create();
    let graph = app.resolve::<GraphClient>().await;
    app.scope(async || {
        let other_token = "https://login.microsoftonline.com/other-tenant/oauth2/v2.0/token";
        let http = laravel::http::client::fake()
            .prevent_stray_requests()
            .with(other_token, serde_json::json!({ "access_token": "t" }))
            .with(SEND_URL, 202)
            .with("https://graph.microsoft.com/v1.0/me", 200);

        mail::to("reader@example.test")
            .send(Message::new().text("Hi"))
            .await
            .unwrap();
        graph
            .request(Method::GET, "/me")
            .await
            .unwrap()
            .send()
            .await
            .unwrap();

        let token_requests = http
            .sent()
            .iter()
            .filter(|request| request.url() == other_token)
            .count();
        assert_eq!(
            token_requests, 2,
            "the mailer and the injected client both use the override"
        );
        http.assert_not_sent(common::is_token_request);
    })
    .await;
}

#[laravel::test]
async fn adds_further_named_mailers() {
    let app = common::configure()
        .with_config(|config, _| {
            let shared = config
                .section::<MicrosoftGraph>()
                .clone()
                .save_to_sent_items(true);
            config.mail.add_mailer("archived", shared);
        })
        .create();
    app.scope(async || {
        let http = fake().with(SEND_URL, 202);
        mail::mailer("archived")
            .to("reader@example.test")
            .send(Message::new().text("Hi"))
            .await
            .unwrap();
        http.assert_sent(|request| json(request)["saveToSentItems"] == true);
    })
    .await;
}

#[laravel::test(app = common::create)]
async fn the_test_command_sends_with_explicit_options(app: Application) {
    let http = fake().with(
        "https://graph.microsoft.com/v1.0/users/custom@example.test/sendMail",
        202,
    );

    app.command("msgraph-mail:send-test --mailer microsoft-graph --from custom@example.test --to reader@example.test")
        .await
        .assert_successful()
        .assert_error_output_contains("please check if it arrived at reader@example.test");

    http.assert_sent(|request| {
        let message = &json(request)["message"];
        message["subject"] == "This is a test mail from Microsoft Graph"
            && message["toRecipients"][0]["emailAddress"]["address"] == "reader@example.test"
    });
}

#[laravel::test(app = common::create)]
async fn the_test_command_prompts_for_the_recipient(app: Application) {
    let mail = mail::fake();

    app.command("msgraph-mail:send-test")
        .expects_question(
            "To which email address should we send a test?",
            "prompted@example.test",
        )
        .await
        .assert_successful();

    mail.assert_sent_where::<Message>(|sent| sent.has_to("prompted@example.test"));
}

#[laravel::test(app = common::create)]
async fn the_test_command_rejects_other_mailers(app: Application) {
    for mailer in ["log", "missing"] {
        app.command(&format!(
            "msgraph-mail:send-test --mailer {mailer} --to reader@example.test"
        ))
        .await
        .assert_failed()
        .assert_error_output_contains("must be configured with the microsoft-graph driver");
    }
}
