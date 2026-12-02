use laravel::{
    config::{
        Config, Env,
        mail::{CustomMailer, MailerConfig},
    },
    container::Registrar,
    foundation::ServiceProvider,
    mail::Drivers,
};

use crate::{DRIVER, GraphClient, MicrosoftGraph, MicrosoftGraphTransport, commands::SendTestMail};

/// Registers the `microsoft-graph` driver and mailer, a [`GraphClient`] service, and the
/// `msgraph-mail:send-test` command.
#[derive(Debug, Clone, Copy, Default)]
pub struct MsGraphMailServiceProvider;

/// The package's service provider, for `providers.add(...)` in `src/app.rs`.
#[must_use]
pub const fn service_provider() -> MsGraphMailServiceProvider {
    MsGraphMailServiceProvider
}

impl ServiceProvider for MsGraphMailServiceProvider {
    /// Read the [`MicrosoftGraph`] section from the environment and add a `microsoft-graph`
    /// mailer that uses it. Application config runs afterwards and can change the section.
    fn config(&self, config: &mut Config, env: &Env) {
        config.set(MicrosoftGraph::from_env(env));
        config.mail.add_mailer(DRIVER, MailerConfig::custom(DRIVER));
    }

    fn register(&self, app: &mut Registrar) {
        register(app.mail());
        app.singleton(async |app| {
            GraphClient::new(app.config().section::<MicrosoftGraph>())
                .map_err(|error| laravel::Error::new(500, error))
        });
        app.commands().add::<SendTestMail>();
    }
}

/// Register only the `microsoft-graph` driver. The transport is created on a mailer's first send,
/// from the mailer's own settings or, for a mailer without settings, the [`MicrosoftGraph`] section.
pub fn register(drivers: &mut Drivers) {
    drivers.extend(DRIVER, async |app, definition| {
        let settings = match definition.config() {
            MailerConfig::Custom(CustomMailer { settings: None, .. }) => {
                app.config().section::<MicrosoftGraph>()
            }
            _ => definition.settings::<MicrosoftGraph>()?,
        };
        MicrosoftGraphTransport::new(settings).map_err(|error| laravel::Error::new(500, error))
    });
}
