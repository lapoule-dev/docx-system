//! JSON messages exchanged over the bridge.
//!
//! Clients (docx-mcp server, docx-cli) and add-ins (the Office.js task pane, one
//! connection per open Word document) never talk directly: the bridge routes each
//! client `call` to the add-in showing the requested document and routes the
//! `result` / `error` back, rewriting request ids on the way.

use serde::{Deserialize, Serialize};
use serde_json::Value;

/// A document open in Word, as reported by its add-in.
#[derive(Debug, Clone, Serialize, Deserialize, PartialEq, Eq)]
pub struct DocumentInfo {
    /// `Office.context.document.url`: full local path, or https URL for cloud files.
    pub url: String,
    /// Display name (file name).
    #[serde(default)]
    pub name: String,
}

/// Messages sent by the Office.js add-in.
#[derive(Debug, Deserialize)]
#[serde(tag = "type", rename_all = "snake_case")]
pub enum AddinMessage {
    /// First message: which document this add-in instance drives.
    Hello {
        document: DocumentInfo,
        #[serde(default)]
        version: Option<String>,
    },
    /// The document was saved under another name or moved.
    Document { document: DocumentInfo },
    /// Successful answer to a forwarded call.
    Result { id: u64, #[serde(default)] result: Value },
    /// Failed call.
    Error { id: u64, error: ErrorBody },
}

/// Messages sent by a client (docx-mcp / docx-cli).
#[derive(Debug, Deserialize)]
#[serde(tag = "type", rename_all = "snake_case")]
pub enum ClientMessage {
    /// List the documents whose add-in is connected.
    List { id: Value },
    /// Call `method` on the add-in showing `document`.
    Call {
        id: Value,
        document: String,
        method: String,
        #[serde(default)]
        params: Value,
    },
}

#[derive(Debug, Clone, Serialize, Deserialize, PartialEq, Eq)]
pub struct ErrorBody {
    #[serde(default)]
    pub code: String,
    pub message: String,
}

impl ErrorBody {
    pub fn new(code: &str, message: impl Into<String>) -> Self {
        Self { code: code.to_string(), message: message.into() }
    }
}

/// Outgoing messages (to clients and add-ins).
#[derive(Debug, Serialize)]
#[serde(tag = "type", rename_all = "snake_case")]
pub enum Outgoing<'a> {
    Call { id: u64, method: &'a str, params: &'a Value },
    Result { id: &'a Value, result: &'a Value },
    Error { id: &'a Value, error: ErrorBody },
}

impl Outgoing<'_> {
    pub fn to_text(&self) -> String {
        // Serializing these plain structures cannot fail.
        serde_json::to_string(self).unwrap_or_else(|_| "{}".to_string())
    }
}
