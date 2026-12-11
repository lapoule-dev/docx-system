//! Locations and settings shared by the bridge and its clients.

use std::fs;
use std::path::{Path, PathBuf};
use std::time::Duration;

use rand::RngCore;

/// Default TCP port on 127.0.0.1. The add-in connects to `wss://localhost:<port>`.
pub const DEFAULT_PORT: u16 = 47120;

/// Origin of the hosted task pane, the only page allowed to act as an add-in.
pub const DEFAULT_ADDIN_ORIGIN: &str = "https://docx.lapoule.dev";

pub struct BridgeConfig {
    pub port: u16,
    /// `None` serves plain `ws://` (tests, local development).
    pub tls: Option<TlsFiles>,
    /// Origins accepted on `/addin` (exact match).
    pub allowed_origins: Vec<String>,
    /// Secret clients present as `Authorization: Bearer <token>` on `/client`.
    pub token: String,
    pub call_timeout: Duration,
}

pub struct TlsFiles {
    pub cert: PathBuf,
    pub key: PathBuf,
}

/// `DOCX_WORD_BRIDGE_DIR`, else `<local data dir>/docx-mcp/word-bridge`
/// (next to the session storage).
pub fn bridge_dir() -> PathBuf {
    if let Ok(dir) = std::env::var("DOCX_WORD_BRIDGE_DIR") {
        if !dir.is_empty() {
            return PathBuf::from(dir);
        }
    }
    dirs::data_local_dir()
        .unwrap_or_else(std::env::temp_dir)
        .join("docx-mcp")
        .join("word-bridge")
}

pub fn port_from_env() -> u16 {
    std::env::var("DOCX_WORD_BRIDGE_PORT")
        .ok()
        .and_then(|p| p.parse().ok())
        .unwrap_or(DEFAULT_PORT)
}

pub fn token_path(dir: &Path) -> PathBuf {
    dir.join("token")
}

/// Read the client token, creating it (random, owner-only) on first use.
pub fn load_or_create_token(dir: &Path) -> std::io::Result<String> {
    let path = token_path(dir);
    if let Ok(existing) = fs::read_to_string(&path) {
        let t = existing.trim().to_string();
        if t.len() >= 32 {
            return Ok(t);
        }
    }
    fs::create_dir_all(dir)?;
    let mut bytes = [0u8; 32];
    rand::thread_rng().fill_bytes(&mut bytes);
    let token = hex::encode(bytes);
    write_private(&path, token.as_bytes())?;
    Ok(token)
}

/// Write a file readable by the current user only (on Unix; Windows keeps the
/// per-user profile ACLs of the local data directory).
pub fn write_private(path: &Path, data: &[u8]) -> std::io::Result<()> {
    fs::write(path, data)?;
    #[cfg(unix)]
    {
        use std::os::unix::fs::PermissionsExt;
        fs::set_permissions(path, fs::Permissions::from_mode(0o600))?;
    }
    Ok(())
}

/// Constant-time comparison of two secrets.
pub fn same_secret(a: &str, b: &str) -> bool {
    let (a, b) = (a.as_bytes(), b.as_bytes());
    if a.len() != b.len() {
        return false;
    }
    a.iter().zip(b).fold(0u8, |acc, (x, y)| acc | (x ^ y)) == 0
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn token_is_created_once_and_reused() {
        let dir = tempfile::TempDir::new().unwrap();
        let t1 = load_or_create_token(dir.path()).unwrap();
        let t2 = load_or_create_token(dir.path()).unwrap();
        assert_eq!(t1, t2);
        assert_eq!(t1.len(), 64);
        #[cfg(unix)]
        {
            use std::os::unix::fs::PermissionsExt;
            let mode = fs::metadata(token_path(dir.path())).unwrap().permissions().mode();
            assert_eq!(mode & 0o777, 0o600);
        }
    }

    #[test]
    fn secrets_compare() {
        assert!(same_secret("abc", "abc"));
        assert!(!same_secret("abc", "abd"));
        assert!(!same_secret("abc", "ab"));
    }
}
