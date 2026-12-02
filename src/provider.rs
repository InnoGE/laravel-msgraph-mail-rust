use laravel::{
    config::{Config, Env},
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
    /// Read the [`MicrosoftGraph`] section from the environment and add it as the
    /// `microsoft-graph` mailer. Application config runs afterwards and can replace both.
    fn config(&self, config: &mut Config, env: &Env) {
        let settings = MicrosoftGraph::from_env(env);
        config.mail.add_mailer(DRIVER, settings.clone());
        config.set(settings);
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

/// Register only the `microsoft-graph` driver. The transport is created on a mailer's first send.
pub fn register(drivers: &mut Drivers) {
    drivers.extend(DRIVER, async |_app, definition| {
        MicrosoftGraphTransport::new(definition.settings::<MicrosoftGraph>()?)
            .map_err(|error| laravel::Error::new(500, error))
    });
}
