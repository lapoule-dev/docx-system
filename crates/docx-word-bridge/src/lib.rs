//! Local bridge between docx-mcp (MCP server, CLI) and the Office.js Word add-in.
//!
//! The add-in (task pane hosted on docx.lapoule.dev, one per open document)
//! connects to `wss://localhost:<port>/addin`; docx-mcp connects to `/client`
//! with a per-user token. The bridge routes JSON-RPC calls from clients to the
//! add-in that shows the requested document.

pub mod cert;
pub mod config;
pub mod hub;
pub mod protocol;
pub mod server;
