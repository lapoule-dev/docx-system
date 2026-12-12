use std::time::Duration;

use anyhow::Result;
use clap::{Parser, Subcommand};
use tracing_subscriber::EnvFilter;

use docx_word_bridge::cert::{self, CertPaths};
use docx_word_bridge::config::{self, BridgeConfig, DEFAULT_ADDIN_ORIGIN};
use docx_word_bridge::server;

#[derive(Parser)]
#[command(name = "docx-word-bridge", version, about = "Local WebSocket bridge between docx-mcp and the Office.js Word add-in")]
struct Cli {
    #[command(subcommand)]
    command: Option<Command>,
}

#[derive(Subcommand)]
enum Command {
    /// Run the bridge (default).
    Serve {
        /// Port on 127.0.0.1 (default 47120, or DOCX_WORD_BRIDGE_PORT).
        #[arg(long)]
        port: Option<u16>,
        /// Serve plain ws:// instead of wss:// (development only).
        #[arg(long)]
        insecure: bool,
        /// Additional origin allowed to connect as the add-in (repeatable).
        #[arg(long = "allow-origin")]
        allow_origin: Vec<String>,
        /// Seconds before a call to Word is abandoned.
        #[arg(long, default_value_t = 120)]
        timeout_secs: u64,
    },
    /// Local TLS certificate for wss://localhost.
    Cert {
        #[command(subcommand)]
        action: CertAction,
    },
    /// Print where the client token is stored.
    TokenPath,
}

#[derive(Subcommand)]
enum CertAction {
    /// Generate the certificates if needed and trust the local CA (asks for confirmation).
    Install,
    /// (Re)generate the CA and the localhost certificate without trusting them.
    Generate,
    /// Stop trusting the local CA and delete the certificates.
    Uninstall,
    /// Print the certificate paths.
    Path,
}

#[tokio::main]
async fn main() -> Result<()> {
    tracing_subscriber::fmt()
        .with_env_filter(EnvFilter::try_from_default_env().unwrap_or_else(|_| EnvFilter::new("info")))
        .with_writer(std::io::stderr)
        .init();

    let cli = Cli::parse();
    let dir = config::bridge_dir();

    match cli.command.unwrap_or(Command::Serve {
        port: None,
        insecure: false,
        allow_origin: Vec::new(),
        timeout_secs: 120,
    }) {
        Command::Serve { port, insecure, allow_origin, timeout_secs } => {
            let token = config::load_or_create_token(&dir)?;
            let tls = if insecure {
                None
            } else {
                let paths = CertPaths::new(&dir);
                if !paths.exist() {
                    anyhow::bail!(
                        "No TLS certificate in {}. Run `docx-word-bridge cert install` once (or use --insecure for development).",
                        dir.display()
                    );
                }
                Some(paths.tls_files())
            };
            let mut allowed_origins = vec![DEFAULT_ADDIN_ORIGIN.to_string()];
            allowed_origins.extend(allow_origin);
            server::run(BridgeConfig {
                port: port.unwrap_or_else(config::port_from_env),
                tls,
                allowed_origins,
                token,
                call_timeout: Duration::from_secs(timeout_secs),
            })
            .await
        }
        Command::Cert { action: CertAction::Uninstall } => {
            cert::uninstall(&dir)?;
            println!("docx-mcp local CA removed.");
            Ok(())
        }
        Command::Cert { action } => {
            let paths = match action {
                CertAction::Uninstall => unreachable!("handled above"),
                CertAction::Install => cert::install(&dir)?,
                CertAction::Generate => cert::generate(&dir)?,
                CertAction::Path => CertPaths::new(&dir),
            };
            println!("ca:   {}", paths.ca.display());
            println!("cert: {}", paths.cert.display());
            println!("key:  {}", paths.key.display());
            Ok(())
        }
        Command::TokenPath => {
            config::load_or_create_token(&dir)?;
            println!("{}", config::token_path(&dir).display());
            Ok(())
        }
    }
}
