#![doc = include_str!("../README.md")]

pub mod commands;
mod config;
mod credentials;
mod error;
mod graph;
mod provider;
mod transport;

pub use config::MicrosoftGraph;
pub use error::{ConfigError, GraphError, InvalidMailer};
pub use graph::{BASE_URL, GraphClient};
pub use provider::{MsGraphMailServiceProvider, register, service_provider};
pub use transport::{MicrosoftGraphTransport, SaveToSentItems};

/// The mail driver and the mailer the provider registers.
pub const DRIVER: &str = "microsoft-graph";
