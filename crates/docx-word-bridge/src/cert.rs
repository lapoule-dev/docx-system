//! Local TLS: a per-machine CA, trusted by the user once, and a `localhost`
//! server certificate signed by it. The hosted task pane (https) can then open
//! `wss://localhost:<port>` without mixed-content or certificate errors, in
//! WebView2 (Windows) as in WKWebView (Mac).

use std::path::{Path, PathBuf};
#[cfg(any(windows, target_os = "macos"))]
use std::process::Command;

use anyhow::{bail, Context, Result};
use rcgen::{
    BasicConstraints, CertificateParams, DnType, ExtendedKeyUsagePurpose, IsCa, KeyPair, KeyUsagePurpose,
};
use time::{Duration, OffsetDateTime};

use crate::config::{write_private, TlsFiles};

pub struct CertPaths {
    pub ca: PathBuf,
    pub ca_key: PathBuf,
    pub cert: PathBuf,
    pub key: PathBuf,
}

impl CertPaths {
    pub fn new(dir: &Path) -> Self {
        Self {
            ca: dir.join("ca.pem"),
            ca_key: dir.join("ca-key.pem"),
            cert: dir.join("localhost.pem"),
            key: dir.join("localhost-key.pem"),
        }
    }

    pub fn exist(&self) -> bool {
        self.ca.exists() && self.ca_key.exists() && self.cert.exists() && self.key.exists()
    }

    pub fn tls_files(&self) -> TlsFiles {
        TlsFiles { cert: self.cert.clone(), key: self.key.clone() }
    }
}

/// Generate the CA and the localhost certificate (overwrites existing files).
pub fn generate(dir: &Path) -> Result<CertPaths> {
    std::fs::create_dir_all(dir).with_context(|| format!("creating {}", dir.display()))?;
    let paths = CertPaths::new(dir);
    let now = OffsetDateTime::now_utc();

    let mut ca_params = CertificateParams::new(Vec::<String>::new())?;
    ca_params.distinguished_name.push(DnType::CommonName, CA_COMMON_NAME);
    ca_params.distinguished_name.push(DnType::OrganizationName, "docx-mcp");
    ca_params.is_ca = IsCa::Ca(BasicConstraints::Constrained(0));
    ca_params.key_usages = vec![KeyUsagePurpose::KeyCertSign, KeyUsagePurpose::CrlSign];
    ca_params.not_before = now - Duration::days(1);
    ca_params.not_after = now + Duration::days(3650);
    let ca_key = KeyPair::generate()?;
    let ca_cert = ca_params.self_signed(&ca_key)?;

    let mut leaf = CertificateParams::new(vec!["localhost".to_string(), "127.0.0.1".to_string()])?;
    leaf.distinguished_name.push(DnType::CommonName, "localhost");
    leaf.extended_key_usages = vec![ExtendedKeyUsagePurpose::ServerAuth];
    leaf.key_usages = vec![KeyUsagePurpose::DigitalSignature, KeyUsagePurpose::KeyEncipherment];
    // Apple rejects TLS server certificates valid for more than 825 days.
    leaf.not_before = now - Duration::days(1);
    leaf.not_after = now + Duration::days(800);
    let leaf_key = KeyPair::generate()?;
    let leaf_cert = leaf.signed_by(&leaf_key, &ca_cert, &ca_key)?;

    std::fs::write(&paths.ca, ca_cert.pem())?;
    write_private(&paths.ca_key, ca_key.serialize_pem().as_bytes())?;
    std::fs::write(&paths.cert, leaf_cert.pem())?;
    write_private(&paths.key, leaf_key.serialize_pem().as_bytes())?;
    Ok(paths)
}

/// Generate the certificates if missing, then ask the OS to trust the CA for
/// the current user (Windows shows a confirmation dialog, macOS asks for the
/// login keychain password).
pub fn install(dir: &Path) -> Result<CertPaths> {
    let paths = CertPaths::new(dir);
    let paths = if paths.exist() { paths } else { generate(dir)? };
    trust_ca(&paths.ca)?;
    Ok(paths)
}

/// Name the CA is issued under (also how the OS stores find it on uninstall).
pub const CA_COMMON_NAME: &str = "docx-mcp local CA";

/// Stop trusting the local CA and delete the certificates (installers' uninstall).
pub fn uninstall(dir: &Path) -> Result<()> {
    let paths = CertPaths::new(dir);
    untrust_ca(&paths.ca)?;
    for file in [&paths.ca, &paths.ca_key, &paths.cert, &paths.key] {
        if file.exists() {
            std::fs::remove_file(file).with_context(|| format!("removing {}", file.display()))?;
        }
    }
    Ok(())
}

#[cfg(windows)]
fn untrust_ca(_ca: &Path) -> Result<()> {
    // certutil fails when the CA is not in the store: nothing to remove then.
    let _ = Command::new("certutil")
        .args(["-user", "-delstore", "Root", CA_COMMON_NAME])
        .status()
        .context("running certutil")?;
    Ok(())
}

#[cfg(target_os = "macos")]
fn untrust_ca(ca: &Path) -> Result<()> {
    if ca.exists() {
        let _ = Command::new("security").arg("remove-trusted-cert").arg(ca).status();
    }
    let _ = Command::new("security")
        .args(["delete-certificate", "-c", CA_COMMON_NAME])
        .status()
        .context("running security delete-certificate")?;
    Ok(())
}

#[cfg(not(any(windows, target_os = "macos")))]
fn untrust_ca(_ca: &Path) -> Result<()> {
    Ok(())
}

#[cfg(windows)]
fn trust_ca(ca: &Path) -> Result<()> {
    let status = Command::new("certutil")
        .args(["-user", "-addstore", "Root"])
        .arg(ca)
        .status()
        .context("running certutil")?;
    if !status.success() {
        bail!("certutil could not add the docx-mcp CA to the user's trusted roots");
    }
    Ok(())
}

#[cfg(target_os = "macos")]
fn trust_ca(ca: &Path) -> Result<()> {
    let keychain = dirs::home_dir()
        .context("no home directory")?
        .join("Library/Keychains/login.keychain-db");
    let status = Command::new("security")
        .args(["add-trusted-cert", "-r", "trustRoot", "-k"])
        .arg(&keychain)
        .arg(ca)
        .status()
        .context("running security add-trusted-cert")?;
    if !status.success() {
        bail!("macOS did not trust the docx-mcp CA (security add-trusted-cert failed)");
    }
    Ok(())
}

#[cfg(not(any(windows, target_os = "macos")))]
fn trust_ca(ca: &Path) -> Result<()> {
    bail!(
        "Trusting a CA is not automated on this platform; add {} to your trust store manually.",
        ca.display()
    )
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn generates_a_ca_and_a_localhost_certificate() {
        let dir = tempfile::TempDir::new().unwrap();
        let paths = generate(dir.path()).unwrap();
        assert!(paths.exist());
        let cert = std::fs::read_to_string(&paths.cert).unwrap();
        assert!(cert.starts_with("-----BEGIN CERTIFICATE-----"));
        let key = std::fs::read_to_string(&paths.key).unwrap();
        assert!(key.contains("PRIVATE KEY"));
    }
}
