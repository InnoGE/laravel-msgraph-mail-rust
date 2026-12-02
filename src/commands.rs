//! The package's console commands.

use laravel::{
    console::{Console, clap},
    mail::{self, Message},
};

use crate::{DRIVER, InvalidMailer};

/// Send a test email through a Microsoft Graph mailer.
#[derive(Debug, clap::Parser)]
#[command(name = "msgraph-mail:send-test")]
pub struct SendTestMail {
    /// The sender mailbox (defaults to `MAIL_FROM_ADDRESS`).
    #[arg(long)]
    pub from: Option<String>,
    /// The recipient (prompted when omitted).
    #[arg(long)]
    pub to: Option<String>,
    /// The mailer to send through (defaults to the default mailer).
    #[arg(long)]
    pub mailer: Option<String>,
}

#[laravel::console::command]
impl SendTestMail {
    async fn handle(self, console: &mut Console) -> laravel::Result<()> {
        let config = laravel::config();
        let name = self.mailer.as_deref().unwrap_or(&config.mail.default);
        if config
            .mail
            .mailers
            .get(name)
            .is_none_or(|mailer| mailer.driver() != DRIVER)
        {
            return Err(laravel::Error::new(
                500,
                InvalidMailer { name: name.into() },
            ));
        }
        let to = match self.to {
            Some(to) => to,
            None => {
                console
                    .ask("To which email address should we send a test?")
                    .default(config.mail.from.email())
                    .await?
            }
        };
        let mut message = Message::new()
            .subject("This is a test mail from Microsoft Graph")
            .text("Your Microsoft Graph mailer is working.")
            .html("<p>Your Microsoft Graph mailer is working.</p>");
        if let Some(from) = self.from {
            message = message.from(from);
        }
        console.info("Sending test email...");
        mail::mailer(name).to(&to).send(message).await?;
        console.info(format!(
            "A test mail has been sent, please check if it arrived at {to}."
        ));
        Ok(())
    }
}
