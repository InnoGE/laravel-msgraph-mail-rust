//! Sending through `sendMail`: bodies, recipients, attachments, headers and options.

mod common;

use common::{SEND_URL, fake, json};
use innoge_msgraph_mail::SaveToSentItems;
use laravel::{
    Application,
    http::client,
    mail::{self, Address, Attachment, Message},
    time::ToSpan,
};
use serde_json::json;

#[laravel::test(app = common::create)]
async fn sends_html_mail_with_the_access_token() {
    let http = fake().with(SEND_URL, 202);

    mail::to("reader@example.test")
        .send(Message::new().subject("Hello").html("<p>Hi</p>").text("Hi"))
        .await
        .unwrap();

    http.assert_sent(|request| {
        let body = json(request);
        request.url() == SEND_URL
            && request.has_header("authorization", "Bearer graph-token")
            && body["saveToSentItems"] == false
            && body["message"]["subject"] == "Hello"
            && body["message"]["body"] == json!({ "contentType": "HTML", "content": "<p>Hi</p>" })
            && body["message"]["from"] == json!({ "emailAddress": { "address": "sender@example.test", "name": "Laravel" } })
            && body["message"]["toRecipients"] == json!([{ "emailAddress": { "address": "reader@example.test" } }])
            && body["message"]["attachments"] == json!([])
    });
}

#[laravel::test(app = common::create)]
async fn sends_text_mail() {
    let http = fake().with(SEND_URL, 202);

    mail::to("reader@example.test")
        .send(Message::new().subject("Plain").text("Just text"))
        .await
        .unwrap();

    http.assert_sent(|request| {
        json(request)["message"]["body"] == json!({ "contentType": "Text", "content": "Just text" })
    });
}

#[laravel::test(app = common::create)]
async fn keeps_cc_bcc_reply_to_and_display_names_apart() {
    let http = fake().with(SEND_URL, 202);

    let message = Message::new()
        .text("Hi")
        .cc(Address::new("cc@example.test").with_name("Carbon Copy"))
        .bcc("bcc@example.test")
        .reply_to("replies@example.test");
    mail::to(Address::new("reader@example.test").with_name("Reader"))
        .send(message)
        .await
        .unwrap();

    http.assert_sent(|request| {
        let message = &json(request)["message"];
        message["toRecipients"] == json!([{ "emailAddress": { "address": "reader@example.test", "name": "Reader" } }])
            && message["ccRecipients"] == json!([{ "emailAddress": { "address": "cc@example.test", "name": "Carbon Copy" } }])
            && message["bccRecipients"] == json!([{ "emailAddress": { "address": "bcc@example.test" } }])
            && message["replyTo"] == json!([{ "emailAddress": { "address": "replies@example.test" } }])
    });
}

#[laravel::test(app = common::create)]
async fn sends_from_the_mailbox_the_message_names() {
    let other = "https://graph.microsoft.com/v1.0/users/other@example.test/sendMail";
    let http = fake().with(other, 202);

    mail::to("reader@example.test")
        .send(Message::new().text("Hi").from("other@example.test"))
        .await
        .unwrap();

    http.assert_sent(|request| request.url() == other);
}

#[laravel::test(app = common::create)]
async fn serializes_named_attachments_with_explicit_content_types() {
    let http = fake().with(SEND_URL, 202);

    let message = Message::new()
        .text("See attached")
        .attach(Attachment::from_bytes(b"first".to_vec(), "notes.txt").content_type("text/plain"))
        .attach(Attachment::from_bytes(b"%PDF".to_vec(), "invoice.pdf"));
    mail::to("reader@example.test").send(message).await.unwrap();

    http.assert_sent(|request| {
        json(request)["message"]["attachments"]
            == json!([
                {
                    "@odata.type": "#microsoft.graph.fileAttachment",
                    "name": "notes.txt",
                    "contentType": "text/plain",
                    "contentBytes": "Zmlyc3Q=",
                    "contentId": null,
                    "isInline": false,
                },
                {
                    "@odata.type": "#microsoft.graph.fileAttachment",
                    "name": "invoice.pdf",
                    "contentType": "application/pdf",
                    "contentBytes": "JVBERg==",
                    "contentId": null,
                    "isInline": false,
                },
            ])
    });
}

#[laravel::test(app = common::create)]
async fn sends_inline_images_with_unique_content_ids_next_to_regular_attachments() {
    let http = fake().with(SEND_URL, 202);

    let message = Message::new()
        .html(r#"<img src="cid:logo"><img src="cid:banner">"#)
        .embed("logo", Attachment::from_bytes(b"png".to_vec(), "logo.png"))
        .embed(
            "banner",
            Attachment::from_bytes(b"jpg".to_vec(), "banner.jpg"),
        )
        .attach(Attachment::from_bytes(b"text".to_vec(), "terms.txt"));
    mail::to("reader@example.test").send(message).await.unwrap();

    http.assert_sent(|request| {
        let attachments = &json(request)["message"]["attachments"];
        attachments[0]["contentId"] == "logo"
            && attachments[0]["isInline"] == true
            && attachments[0]["contentType"] == "image/png"
            && attachments[1]["contentId"] == "banner"
            && attachments[1]["isInline"] == true
            && attachments[2]["contentId"].is_null()
            && attachments[2]["isInline"] == false
    });
}

#[laravel::test(app = common::create)]
async fn forwards_only_custom_x_headers() {
    let http = fake().with(SEND_URL, 202);

    let message = Message::new()
        .text("Hi")
        .header("X-Campaign", "spring")
        .header("List-Unsubscribe", "<mailto:leave@example.test>")
        .tag("category", "welcome");
    mail::to("reader@example.test").send(message).await.unwrap();

    http.assert_sent(|request| {
        json(request)["message"]["internetMessageHeaders"]
            == json!([{ "name": "X-Campaign", "value": "spring" }])
    });
}

#[laravel::test(app = common::create)]
async fn omits_internet_message_headers_without_custom_headers() {
    let http = fake().with(SEND_URL, 202);

    mail::to("reader@example.test")
        .send(Message::new().text("Hi"))
        .await
        .unwrap();

    http.assert_sent(|request| {
        json(request)["message"]
            .get("internetMessageHeaders")
            .is_none()
    });
}

#[laravel::test]
async fn saves_to_sent_items_when_the_mailer_says_so() {
    let app = common::configure()
        .with_env("MAIL_SAVE_TO_SENT_ITEMS", "true")
        .create();
    app.scope(async || {
        let http = fake().with(SEND_URL, 202);

        mail::to("reader@example.test")
            .send(Message::new().text("Hi"))
            .await
            .unwrap();
        mail::to("reader@example.test")
            .send(Message::new().text("Hi").with(SaveToSentItems(false)))
            .await
            .unwrap();

        let bodies: Vec<_> = http
            .sent()
            .iter()
            .filter(|request| request.url() == SEND_URL)
            .map(json)
            .collect();
        assert_eq!(bodies[0]["saveToSentItems"], true);
        assert_eq!(bodies[1]["saveToSentItems"], false);
    })
    .await;
}

#[laravel::test(app = common::create)]
async fn a_message_can_ask_to_be_saved_to_sent_items() {
    let http = fake().with(SEND_URL, 202);

    mail::to("reader@example.test")
        .send(Message::new().text("Hi").with(SaveToSentItems(true)))
        .await
        .unwrap();

    http.assert_sent(|request| json(request)["saveToSentItems"] == true);
}

#[laravel::test(app = common::create)]
async fn queued_mail_keeps_its_save_to_sent_items_option() {
    let http = fake().with(SEND_URL, 202);

    mail::to("reader@example.test")
        .queue(Message::new().text("Hi").with(SaveToSentItems(true)))
        .await
        .unwrap();

    http.assert_sent(|request| {
        request.url() == SEND_URL && json(request)["saveToSentItems"] == true
    });
}

#[laravel::test(app = common::create)]
async fn caches_the_access_token_until_shortly_before_it_expires(app: Application) {
    let http = fake().with(SEND_URL, 202);
    let send = async || {
        mail::to("reader@example.test")
            .send(Message::new().text("Hi"))
            .await
            .unwrap()
    };

    send().await;
    send().await;
    app.travel(3539.seconds());
    send().await;
    assert_eq!(
        http.sent()
            .iter()
            .filter(|request| common::is_token_request(request))
            .count(),
        1
    );

    app.travel(2.seconds());
    send().await;
    assert_eq!(
        http.sent()
            .iter()
            .filter(|request| common::is_token_request(request))
            .count(),
        2
    );
}

#[laravel::test(app = common::create)]
async fn requests_the_token_with_the_client_secret() {
    let http = fake().with(SEND_URL, 202);

    mail::to("reader@example.test")
        .send(Message::new().text("Hi"))
        .await
        .unwrap();

    http.assert_sent(|request| {
        let form: std::collections::HashMap<String, String> =
            serde_urlencoded::from_bytes(request.body()).unwrap();
        common::is_token_request(request)
            && form["grant_type"] == "client_credentials"
            && form["client_id"] == "client-id"
            && form["client_secret"] == "client-secret"
            && form["scope"] == "https://graph.microsoft.com/.default"
    });
}

#[laravel::test(app = common::create)]
async fn fails_when_the_token_response_has_no_access_token() {
    let http = client::fake()
        .prevent_stray_requests()
        .with(common::TOKEN_URL, json!({ "token_type": "Bearer" }));

    let error = mail::to("reader@example.test")
        .send(Message::new().text("Hi"))
        .await
        .unwrap_err();

    assert!(error.to_string().contains("access_token"), "{error}");
    http.assert_sent_count(1);
}

#[laravel::test(app = common::create)]
async fn a_graph_rejection_keeps_the_http_error_so_queues_fail_for_good() {
    let _http = fake().with(
        SEND_URL,
        client::response()
            .status(400)
            .json(json!({ "error": { "code": "ErrorInvalidRecipients" } })),
    );

    let error = mail::to("reader@example.test")
        .send(Message::new().text("Hi"))
        .await
        .unwrap_err();

    let source = error
        .downcast_ref::<client::Error>()
        .expect("the client error is the source");
    assert!(source.is_permanent());
    assert!(error.to_string().contains("sending the email"), "{error}");
}
