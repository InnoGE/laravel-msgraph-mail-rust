# Laravel Microsoft Graph Mail for Laravel Rust

[![CI](https://github.com/InnoGE/laravel-msgraph-mail-rust/actions/workflows/ci.yml/badge.svg)](https://github.com/InnoGE/laravel-msgraph-mail-rust/actions/workflows/ci.yml)

- [Introduction](#introduction)
- [Installation](#installation)
    - [Framework Versions](#framework-versions)
    - [Registering the Entra App](#registering-the-entra-app)
    - [Configuring the Mailer](#configuring-the-mailer)
    - [Certificate Authentication](#certificate-authentication)
- [Sending Mail](#sending-mail)
    - [Saving Mail to Sent Items](#saving-mail-to-sent-items)
    - [Large Attachments](#large-attachments)
    - [Sending a Test Mail](#sending-a-test-mail)
- [Using the Graph Client](#using-the-graph-client)
- [Testing](#testing)

<a name="introduction"></a>
## Introduction

Microsoft 365 is retiring basic authentication for SMTP, and sending through a shared Exchange mailbox with a password
was never a great idea anyway. This package gives [Laravel Rust](https://laravel.com/rust) a `microsoft-graph` mail
transport that sends your mail through the Microsoft Graph API instead, authenticated as an Entra app with a client
secret or a certificate.

It is the Rust port of [innoge/laravel-msgraph-mail](https://github.com/InnoGE/laravel-msgraph-mail). Your mailables,
notifications and `mail::to(...)` calls stay exactly as they are. You only switch the mailer:

```ini
MAIL_MAILER=microsoft-graph
```

Large attachments are sent through Microsoft Graph upload sessions automatically, so a 20 MB PDF works just like a
two-line password reset.

<a name="installation"></a>
## Installation

The package requires Rust 1.99+ and Laravel Rust 0.1.4 or newer:

```shell
cargo add innoge-laravel-msgraph-mail
```

Then register the service provider in your application's `src/app.rs`:

```rust
use innoge_msgraph_mail::service_provider;
use laravel::Application;

let app = Application::configure()
    .with_providers(|providers| {
        providers.add(service_provider());
    })
    .create();
```

<a name="framework-versions"></a>
### Framework Versions

This is the Laravel Rust package. For Laravel on PHP, use [innoge/laravel-msgraph-mail](https://github.com/InnoGE/laravel-msgraph-mail), and for Laravel Go [github.com/InnoGE/laravel-msgraph-mail-go](https://github.com/InnoGE/laravel-msgraph-mail-go). Pick the package and version for your framework:

| Framework | Package | Version |
|---|---|---|
| Laravel 12, 13 (PHP 8.3+) | [`innoge/laravel-msgraph-mail`](https://github.com/InnoGE/laravel-msgraph-mail) | 3.x |
| Laravel 11 to 13 (PHP 8.2+) | [`innoge/laravel-msgraph-mail`](https://github.com/InnoGE/laravel-msgraph-mail) | 2.x |
| Laravel 9.38 to 13 (PHP 8.1+) | [`innoge/laravel-msgraph-mail`](https://github.com/InnoGE/laravel-msgraph-mail) | 1.x |
| [Laravel Rust](https://laravel.com/rust) 0.1.4 to 0.3 (Rust 1.99+) | [`innoge-laravel-msgraph-mail`](https://github.com/InnoGE/laravel-msgraph-mail-rust) | 1.x |
| [Laravel Go](https://github.com/laravel/go) 0.3 (Go 1.27+) | [`github.com/InnoGE/laravel-msgraph-mail-go`](https://github.com/InnoGE/laravel-msgraph-mail-go) | 0.1.x |

<a name="registering-the-entra-app"></a>
### Registering the Entra App

The transport authenticates as a Microsoft Entra app with an application permission:

1. In the [Entra admin center](https://entra.microsoft.com), go to **App registrations** and create a new
   registration. Note the **Application (client) ID** and the **Directory (tenant) ID**.
2. Under **Certificates & secrets**, create a client secret, or upload a certificate if you'd rather not rotate
   secrets (see [Certificate Authentication](#certificate-authentication)).
3. Under **API permissions**, add the Microsoft Graph **application** permission `Mail.Send` and grant admin consent.
   If you send [large attachments](#large-attachments), add `Mail.ReadWrite` as well.
4. Limit the app to the mailboxes it may send from. An application permission covers every mailbox in your tenant by
   default, so restrict it with [RBAC for Applications](https://learn.microsoft.com/exchange/permissions-exo/application-rbac)
   or an Application Access Policy.

<a name="configuring-the-mailer"></a>
### Configuring the Mailer

The provider reads a `MicrosoftGraph` config section from the environment and adds a `microsoft-graph` mailer that
uses it. Add your credentials to the
`.env` file and switch the default mailer:

```ini
MAIL_MAILER=microsoft-graph
MAIL_FROM_ADDRESS=noreply@example.com

MICROSOFT_GRAPH_TENANT_ID=
MICROSOFT_GRAPH_CLIENT_ID=
MICROSOFT_GRAPH_CLIENT_SECRET=

# Optional. Keep sent mail in the sender's "Sent Items" folder. Defaults to false.
MAIL_SAVE_TO_SENT_ITEMS=false
```

Mail is sent from the mailbox in the email's `from` address, which defaults to `MAIL_FROM_ADDRESS`. It must be the
primary SMTP address of a real mailbox in your tenant.

Nothing contacts Microsoft while the application boots. The transport is created on the mailer's first send, so wrong
settings fail that send with a `ConfigError`.

To configure it in code instead, replace or change the section in your `with_config` callback, which runs after the
provider. The `microsoft-graph` mailer and the [Graph client](#using-the-graph-client) both use the section. Further
mailers take their own settings:

```rust
use innoge_msgraph_mail::{MicrosoftGraph, service_provider};
use laravel::Application;

let app = Application::configure()
    .with_providers(|providers| {
        providers.add(service_provider());
    })
    .with_config(|config, _| {
        // Used by the `microsoft-graph` mailer and the Graph client.
        config.set(MicrosoftGraph::new("tenant-id", "client-id").client_secret("secret"));

        // A further mailer for the same app that keeps its mail in "Sent Items".
        let archive = config.section::<MicrosoftGraph>().clone().save_to_sent_items(true);
        config.mail.add_mailer("archive", archive);
    })
    .create();
# assert!(app.config().mail.mailers.contains_key("microsoft-graph"));
```

If your application defines its own `mail` config section, add the mailer there as well with
`mail.add_mailer("microsoft-graph", MailerConfig::custom("microsoft-graph"))`, because your section replaces the one
the provider added to.

<a name="certificate-authentication"></a>
### Certificate Authentication

Client secrets expire, and an expired secret means mail silently stops going out. Certificates are the more robust
choice. Upload the certificate to your app registration under **Certificates & secrets**, then set:

```ini
# PEM content or a local file path for each.
MICROSOFT_GRAPH_CERTIFICATE=/etc/secrets/graph-certificate.pem
MICROSOFT_GRAPH_PRIVATE_KEY=/etc/secrets/graph-private-key.pem
# Only needed for an encrypted private key.
MICROSOFT_GRAPH_KEY_PASSPHRASE=
```

A certificate takes precedence over a client secret. The private key may be a PKCS#8 key (`BEGIN PRIVATE KEY`), an
encrypted PKCS#8 key (`BEGIN ENCRYPTED PRIVATE KEY`) or an RSA key (`BEGIN RSA PRIVATE KEY`). File paths must point to
local files, URLs are never fetched, and no error message ever contains your key or passphrase.

<a name="sending-mail"></a>
## Sending Mail

There's nothing new to learn. Once the mailer is configured, send mail the way you always do:

```rust,no_run
use laravel::mail::{self, Message};

# async fn example() -> laravel::Result<()> {
mail::to("customer@example.com")
    .send(Message::new().subject("Your order has shipped").text("It is on its way."))
    .await?;

// Or, when microsoft-graph isn't your default mailer:
mail::mailer("microsoft-graph")
    .to("customer@example.com")
    .send(Message::new().subject("Your order has shipped").text("It is on its way."))
    .await?;
# Ok(())
# }
```

HTML and text bodies, Cc, Bcc, Reply-To, display names, attachments and inline images (`Message::embed`) are all
supported. Custom headers whose names start with `X-` are sent as internet message headers; Microsoft Graph accepts no
others, so the transport drops them, along with tags.

Microsoft Graph accepts a mail without returning a message ID, and a rejected mail fails the send with the Graph error
as its source. Queued mail that Graph rejects with a 4xx status fails without retrying, while outages are retried.

<a name="saving-mail-to-sent-items"></a>
### Saving Mail to Sent Items

By default, sent mail isn't kept in the sender's "Sent Items" folder. You may change the default with
`MAIL_SAVE_TO_SENT_ITEMS`, or decide per message with the `SaveToSentItems` option. The option is kept when the mail is
queued:

```rust
use innoge_msgraph_mail::SaveToSentItems;
use laravel::mail::Message;

let message = Message::new()
    .subject("Your invoice")
    .text("Please find your invoice attached.")
    .with(SaveToSentItems(true));
```

<a name="large-attachments"></a>
### Large Attachments

Microsoft Graph rejects `sendMail` requests larger than about 4 MB. When your mail is bigger, the transport creates a
draft, uploads the attachments in chunks through [upload sessions](https://learn.microsoft.com/graph/outlook-large-attachments)
and then sends the draft. You don't have to do anything, but this path needs the `Mail.ReadWrite` application
permission. Without it, the send fails with `GraphError::MissingMailReadWritePermission`, which tells you exactly that.

Microsoft always keeps a sent draft in "Sent Items". When saving to Sent Items is disabled, the transport removes it
again afterwards, and a failed send deletes its draft. Laravel Rust limits an email's attachments to 25 MiB in total.

<a name="sending-a-test-mail"></a>
### Sending a Test Mail

The provider registers a console command that sends a short test mail through a Microsoft Graph mailer:

```shell
cargo run -- msgraph-mail:send-test --to you@example.com
```

`--mailer` picks the mailer (the default mailer otherwise) and `--from` the sender mailbox. Without `--to`, the command
asks for the recipient.

<a name="using-the-graph-client"></a>
## Using the Graph Client

The authenticated client behind the transport is available for your own Microsoft Graph calls. It caches its access
token, percent-encodes path segments, and only ever sends the token to the Microsoft Graph API. The provider registers
one built from the `MicrosoftGraph` section, so you can inject it:

```rust,no_run
use innoge_msgraph_mail::GraphClient;
use laravel::container::Inject;
use laravel::http::Method;
use serde_json::Value;

# async fn example(graph: Inject<GraphClient>) -> laravel::Result<()> {
let path = GraphClient::path(["users", "support@example.com", "messages"])
    .map_err(|error| laravel::Error::new(500, error))?;
let messages: Value = graph
    .request(Method::GET, &path)
    .await?
    .ensure_successful()
    .send()
    .await?
    .json()?;
# Ok(())
# }
```

`request` also accepts absolute Graph URLs, such as an `@odata.nextLink`, and refuses every other URL. Create a client
for another app registration with `GraphClient::new(&MicrosoftGraph::new(...))`.

<a name="testing"></a>
## Testing

Laravel's `mail::fake()` works as usual. To test the transport itself, fake the HTTP client; no Microsoft account is
needed:

```rust,ignore
let http = laravel::http::client::fake()
    .prevent_stray_requests()
    .with("https://login.microsoftonline.com/*", serde_json::json!({ "access_token": "token" }))
    .with("https://graph.microsoft.com/v1.0/users/*/sendMail", 202);
```

To run this package's own checks:

```shell
cargo fmt --all -- --check
cargo clippy --locked --all-targets -- -D warnings
cargo test --locked
```

## Changelog

Please see the [CHANGELOG](CHANGELOG.md) for what has changed recently.

## Contributing

Please see [CONTRIBUTING](CONTRIBUTING.md) for details.

## Security Vulnerabilities

Please review [our security policy](SECURITY.md) on how to report security vulnerabilities.

## Credits

- [Tim Geisendoerfer](https://github.com/InnoGE)
- [All Contributors](https://github.com/InnoGE/laravel-msgraph-mail-rust/graphs/contributors)

## License

The MIT License (MIT). Please see the [License File](LICENSE.md) for more information.
