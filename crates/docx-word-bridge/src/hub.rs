//! Routing state: connected add-ins (one per Word document) and calls in flight.

use std::collections::HashMap;
use std::sync::Mutex;

use serde_json::{json, Value};
use tokio::sync::mpsc;
use tracing::{debug, info, warn};

use crate::protocol::{AddinMessage, ClientMessage, DocumentInfo, ErrorBody, Outgoing};

/// Text frames queued for one WebSocket connection.
pub type Outbox = mpsc::UnboundedSender<String>;

struct Addin {
    document: Option<DocumentInfo>,
    tx: Outbox,
}

struct Pending {
    addin: u64,
    client: Outbox,
    client_id: Value,
}

#[derive(Default)]
struct Inner {
    next_id: u64,
    addins: HashMap<u64, Addin>,
    pending: HashMap<u64, Pending>,
}

#[derive(Default)]
pub struct Hub {
    inner: Mutex<Inner>,
}

impl Hub {
    pub fn new() -> Self {
        Self::default()
    }

    fn lock(&self) -> std::sync::MutexGuard<'_, Inner> {
        // A panic while holding the lock leaves plain maps behind: keep going.
        self.inner.lock().unwrap_or_else(|e| e.into_inner())
    }

    /// A new add-in connection; returns its id.
    pub fn register_addin(&self, tx: Outbox) -> u64 {
        let mut inner = self.lock();
        inner.next_id += 1;
        let id = inner.next_id;
        inner.addins.insert(id, Addin { document: None, tx });
        id
    }

    /// The add-in went away: fail its calls in flight.
    pub fn remove_addin(&self, conn: u64) {
        let mut inner = self.lock();
        if let Some(addin) = inner.addins.remove(&conn) {
            if let Some(doc) = addin.document {
                info!("Word add-in disconnected: {}", doc.url);
            }
        }
        let orphaned: Vec<u64> = inner
            .pending
            .iter()
            .filter(|(_, p)| p.addin == conn)
            .map(|(id, _)| *id)
            .collect();
        for id in orphaned {
            if let Some(p) = inner.pending.remove(&id) {
                let _ = p.client.send(
                    Outgoing::Error {
                        id: &p.client_id,
                        error: ErrorBody::new("addin_closed", "The Word add-in for this document disconnected."),
                    }
                    .to_text(),
                );
            }
        }
    }

    pub fn documents(&self) -> Vec<DocumentInfo> {
        self.lock().addins.values().filter_map(|a| a.document.clone()).collect()
    }

    /// Handle a text frame from an add-in.
    pub fn addin_message(&self, conn: u64, text: &str) {
        let msg: AddinMessage = match serde_json::from_str(text) {
            Ok(m) => m,
            Err(e) => {
                warn!("Ignoring malformed add-in message: {e}");
                return;
            }
        };
        let mut inner = self.lock();
        match msg {
            AddinMessage::Hello { document, version } => {
                info!(
                    "Word add-in connected: {} (add-in {})",
                    document.url,
                    version.as_deref().unwrap_or("?")
                );
                if let Some(a) = inner.addins.get_mut(&conn) {
                    a.document = Some(document);
                }
            }
            AddinMessage::Document { document } => {
                if let Some(a) = inner.addins.get_mut(&conn) {
                    a.document = Some(document);
                }
            }
            AddinMessage::Result { id, result } => {
                if let Some(p) = take_pending(&mut inner, conn, id) {
                    let _ = p.client.send(Outgoing::Result { id: &p.client_id, result: &result }.to_text());
                }
            }
            AddinMessage::Error { id, error } => {
                if let Some(p) = take_pending(&mut inner, conn, id) {
                    let _ = p.client.send(Outgoing::Error { id: &p.client_id, error }.to_text());
                }
            }
        }
    }

    /// Handle a text frame from a client. Returns the bridge id of a forwarded
    /// call, so the caller can expire it.
    pub fn client_message(&self, client: &Outbox, text: &str) -> Option<u64> {
        let msg: ClientMessage = match serde_json::from_str(text) {
            Ok(m) => m,
            Err(e) => {
                let _ = client.send(
                    Outgoing::Error { id: &Value::Null, error: ErrorBody::new("bad_request", e.to_string()) }.to_text(),
                );
                return None;
            }
        };

        match msg {
            ClientMessage::List { id } => {
                let docs = self.documents();
                let result = json!({ "documents": docs });
                let _ = client.send(Outgoing::Result { id: &id, result: &result }.to_text());
                None
            }
            ClientMessage::Call { id, document, method, params } => {
                let mut inner = self.lock();
                let target = match find_addin(&inner, &document) {
                    Ok(t) => t,
                    Err(error) => {
                        let _ = client.send(Outgoing::Error { id: &id, error }.to_text());
                        return None;
                    }
                };
                inner.next_id += 1;
                let bridge_id = inner.next_id;
                let frame = Outgoing::Call { id: bridge_id, method: &method, params: &params }.to_text();
                let sent = inner.addins.get(&target).map(|a| a.tx.send(frame).is_ok()).unwrap_or(false);
                if !sent {
                    let _ = client.send(
                        Outgoing::Error { id: &id, error: ErrorBody::new("addin_closed", "The Word add-in disconnected.") }
                            .to_text(),
                    );
                    return None;
                }
                debug!("call {method} -> add-in {target} (#{bridge_id})");
                inner.pending.insert(bridge_id, Pending { addin: target, client: client.clone(), client_id: id });
                Some(bridge_id)
            }
        }
    }

    /// Fail a call that got no answer in time.
    pub fn expire(&self, bridge_id: u64) {
        let mut inner = self.lock();
        if let Some(p) = inner.pending.remove(&bridge_id) {
            let _ = p.client.send(
                Outgoing::Error {
                    id: &p.client_id,
                    error: ErrorBody::new("timeout", "Word did not answer in time (is a dialog open?)."),
                }
                .to_text(),
            );
        }
    }

    pub fn pending_count(&self) -> usize {
        self.lock().pending.len()
    }
}

fn take_pending(inner: &mut Inner, conn: u64, id: u64) -> Option<Pending> {
    // Only the add-in the call went to may answer it.
    match inner.pending.get(&id) {
        Some(p) if p.addin == conn => inner.pending.remove(&id),
        _ => None,
    }
}

/// Normalized form for comparing document locations: forward slashes, no
/// `file://` prefix, case-insensitive (Windows and default macOS volumes are).
pub fn normalize_location(s: &str) -> String {
    let s = s.trim();
    let s = s.strip_prefix("file:///").or_else(|| s.strip_prefix("file://")).unwrap_or(s);
    s.replace('\\', "/").to_lowercase()
}

fn file_name(s: &str) -> &str {
    s.rsplit('/').next().unwrap_or(s)
}

fn find_addin(inner: &Inner, requested: &str) -> Result<u64, ErrorBody> {
    let wanted = normalize_location(requested);
    let docs: Vec<(u64, &DocumentInfo)> =
        inner.addins.iter().filter_map(|(id, a)| a.document.as_ref().map(|d| (*id, d))).collect();

    if let Some((id, _)) = docs.iter().find(|(_, d)| normalize_location(&d.url) == wanted) {
        return Ok(*id);
    }

    // Fall back to the file name when it designates a single open document
    // (Word reports cloud documents by URL, clients know them by local path).
    let name = file_name(&wanted).to_string();
    let by_name: Vec<u64> = docs
        .iter()
        .filter(|(_, d)| {
            file_name(&normalize_location(&d.url)) == name || normalize_location(&d.name) == name
        })
        .map(|(id, _)| *id)
        .collect();
    match by_name.as_slice() {
        [one] => Ok(*one),
        [] => Err(ErrorBody::new(
            "not_found",
            format!("No Word add-in is connected for '{requested}'. Open the document in Word and start the docx-mcp add-in."),
        )),
        _ => Err(ErrorBody::new("ambiguous", format!("Several open documents are named '{name}'."))),
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn outbox() -> (Outbox, mpsc::UnboundedReceiver<String>) {
        mpsc::unbounded_channel()
    }

    fn hello(hub: &Hub, conn: u64, url: &str) {
        hub.addin_message(conn, &json!({"type": "hello", "document": {"url": url, "name": ""}}).to_string());
    }

    #[test]
    fn routes_a_call_and_its_result() {
        let hub = Hub::new();
        let (atx, mut arx) = outbox();
        let a = hub.register_addin(atx);
        hello(&hub, a, "C:\\Docs\\Report.docx");

        let (ctx, mut crx) = outbox();
        let call = json!({"type": "call", "id": "c1", "document": "c:/docs/report.docx", "method": "readFlatOpc", "params": {}});
        let bridge_id = hub.client_message(&ctx, &call.to_string()).expect("forwarded");

        let forwarded: Value = serde_json::from_str(&arx.try_recv().unwrap()).unwrap();
        assert_eq!(forwarded["type"], "call");
        assert_eq!(forwarded["method"], "readFlatOpc");
        assert_eq!(forwarded["id"], bridge_id);

        hub.addin_message(a, &json!({"type": "result", "id": bridge_id, "result": "<pkg/>"}).to_string());
        let answer: Value = serde_json::from_str(&crx.try_recv().unwrap()).unwrap();
        assert_eq!(answer["type"], "result");
        assert_eq!(answer["id"], "c1");
        assert_eq!(answer["result"], "<pkg/>");
        assert_eq!(hub.pending_count(), 0);
    }

    #[test]
    fn unknown_document_is_an_error() {
        let hub = Hub::new();
        let (ctx, mut crx) = outbox();
        let call = json!({"type": "call", "id": 7, "document": "x.docx", "method": "m"});
        assert!(hub.client_message(&ctx, &call.to_string()).is_none());
        let answer: Value = serde_json::from_str(&crx.try_recv().unwrap()).unwrap();
        assert_eq!(answer["error"]["code"], "not_found");
        assert_eq!(answer["id"], 7);
    }

    #[test]
    fn matches_by_file_name_when_unique() {
        let hub = Hub::new();
        let (atx, _arx) = outbox();
        let a = hub.register_addin(atx);
        hello(&hub, a, "https://contoso-my.sharepoint.com/personal/x/Documents/Plan.docx");
        let (ctx, _crx) = outbox();
        let call = json!({"type": "call", "id": 1, "document": "C:\\Users\\x\\OneDrive\\Plan.docx", "method": "m"});
        assert!(hub.client_message(&ctx, &call.to_string()).is_some());
    }

    #[test]
    fn ambiguous_file_name_is_refused() {
        let hub = Hub::new();
        for url in ["C:/a/Plan.docx", "C:/b/Plan.docx"] {
            let (atx, _arx) = outbox();
            let a = hub.register_addin(atx);
            hello(&hub, a, url);
            std::mem::forget(_arx);
        }
        let (ctx, mut crx) = outbox();
        let call = json!({"type": "call", "id": 1, "document": "D:/c/Plan.docx", "method": "m"});
        assert!(hub.client_message(&ctx, &call.to_string()).is_none());
        let answer: Value = serde_json::from_str(&crx.try_recv().unwrap()).unwrap();
        assert_eq!(answer["error"]["code"], "ambiguous");
    }

    #[test]
    fn closing_the_addin_fails_calls_in_flight() {
        let hub = Hub::new();
        let (atx, _arx) = outbox();
        let a = hub.register_addin(atx);
        hello(&hub, a, "/Users/me/doc.docx");
        let (ctx, mut crx) = outbox();
        let call = json!({"type": "call", "id": 3, "document": "/Users/me/doc.docx", "method": "m"});
        hub.client_message(&ctx, &call.to_string()).unwrap();
        hub.remove_addin(a);
        let answer: Value = serde_json::from_str(&crx.try_recv().unwrap()).unwrap();
        assert_eq!(answer["error"]["code"], "addin_closed");
        assert!(hub.documents().is_empty());
    }

    #[test]
    fn only_the_target_addin_can_answer() {
        let hub = Hub::new();
        let (atx, _arx) = outbox();
        let a = hub.register_addin(atx);
        hello(&hub, a, "/a.docx");
        let (btx, _brx) = outbox();
        let b = hub.register_addin(btx);
        hello(&hub, b, "/b.docx");
        let (ctx, mut crx) = outbox();
        let id = hub
            .client_message(&ctx, &json!({"type": "call", "id": 1, "document": "/a.docx", "method": "m"}).to_string())
            .unwrap();
        hub.addin_message(b, &json!({"type": "result", "id": id, "result": "spoofed"}).to_string());
        assert!(crx.try_recv().is_err());
        hub.expire(id);
        let answer: Value = serde_json::from_str(&crx.try_recv().unwrap()).unwrap();
        assert_eq!(answer["error"]["code"], "timeout");
    }
}
