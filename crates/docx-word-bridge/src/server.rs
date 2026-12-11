//! HTTP + WebSocket endpoints.
//!
//! - `GET /health`: liveness and connected documents count.
//! - `GET /addin`: WebSocket for the Office.js task pane. The `Origin` header must
//!   be an allowed origin, so an arbitrary web page cannot pose as the add-in and
//!   receive document content.
//! - `GET /client`: WebSocket for docx-mcp / docx-cli. Requires the bearer token
//!   from the token file and refuses browser requests (any `Origin`), so a web page
//!   cannot drive Word.

use std::net::SocketAddr;
use std::sync::Arc;
use std::time::Duration;

use anyhow::{Context, Result};
use axum::extract::ws::{Message, WebSocket, WebSocketUpgrade};
use axum::extract::State;
use axum::http::{header, HeaderMap, StatusCode};
use axum::response::{IntoResponse, Response};
use axum::routing::get;
use axum::{Json, Router};
use futures::{SinkExt, StreamExt};
use serde_json::json;
use tokio::sync::mpsc;
use tracing::{debug, info, warn};

use crate::config::{same_secret, BridgeConfig};
use crate::hub::Hub;

/// Flat OPC packages with images can be large.
const MAX_MESSAGE_BYTES: usize = 256 * 1024 * 1024;
const PING_INTERVAL: Duration = Duration::from_secs(20);

pub struct AppState {
    pub hub: Hub,
    pub config: BridgeConfig,
}

pub fn app(state: Arc<AppState>) -> Router {
    Router::new()
        .route("/health", get(health))
        .route("/addin", get(addin_upgrade))
        .route("/client", get(client_upgrade))
        .with_state(state)
}

/// Serve on 127.0.0.1 until the process stops.
pub async fn run(config: BridgeConfig) -> Result<()> {
    let addr = SocketAddr::from(([127, 0, 0, 1], config.port));
    let tls = config.tls.as_ref().map(|t| (t.cert.clone(), t.key.clone()));
    let state = Arc::new(AppState { hub: Hub::new(), config });
    let router = app(state);

    match tls {
        Some((cert, key)) => {
            let _ = rustls::crypto::ring::default_provider().install_default();
            let rustls_config = axum_server::tls_rustls::RustlsConfig::from_pem_file(&cert, &key)
                .await
                .with_context(|| format!("loading {} / {}", cert.display(), key.display()))?;
            info!("docx-word-bridge listening on wss://localhost:{}", addr.port());
            axum_server::bind_rustls(addr, rustls_config)
                .serve(router.into_make_service())
                .await
                .context("serving wss")?;
        }
        None => {
            let listener = tokio::net::TcpListener::bind(addr).await.with_context(|| format!("binding {addr}"))?;
            info!("docx-word-bridge listening on ws://localhost:{} (no TLS)", addr.port());
            axum::serve(listener, router).await.context("serving ws")?;
        }
    }
    Ok(())
}

/// Serve plain ws:// on an already bound listener (tests).
pub async fn serve_plain(listener: tokio::net::TcpListener, config: BridgeConfig) -> Result<()> {
    let state = Arc::new(AppState { hub: Hub::new(), config });
    axum::serve(listener, app(state)).await.context("serving ws")
}

async fn health(State(state): State<Arc<AppState>>) -> Json<serde_json::Value> {
    Json(json!({
        "ok": true,
        "service": "docx-word-bridge",
        "version": env!("CARGO_PKG_VERSION"),
        "documents": state.hub.documents().len(),
    }))
}

async fn addin_upgrade(State(state): State<Arc<AppState>>, headers: HeaderMap, ws: WebSocketUpgrade) -> Response {
    let origin = headers.get(header::ORIGIN).and_then(|v| v.to_str().ok()).unwrap_or("");
    if !state.config.allowed_origins.iter().any(|o| o == origin) {
        warn!("Refused add-in connection from origin '{origin}'");
        return (StatusCode::FORBIDDEN, "origin not allowed").into_response();
    }
    ws.max_message_size(MAX_MESSAGE_BYTES)
        .max_frame_size(MAX_MESSAGE_BYTES)
        .on_upgrade(move |socket| addin_session(state, socket))
}

async fn client_upgrade(State(state): State<Arc<AppState>>, headers: HeaderMap, ws: WebSocketUpgrade) -> Response {
    if headers.contains_key(header::ORIGIN) {
        return (StatusCode::FORBIDDEN, "browser clients are not allowed").into_response();
    }
    let presented = headers
        .get(header::AUTHORIZATION)
        .and_then(|v| v.to_str().ok())
        .and_then(|v| v.strip_prefix("Bearer "))
        .unwrap_or("");
    if !same_secret(presented, &state.config.token) {
        return (StatusCode::UNAUTHORIZED, "invalid token").into_response();
    }
    ws.max_message_size(MAX_MESSAGE_BYTES)
        .max_frame_size(MAX_MESSAGE_BYTES)
        .on_upgrade(move |socket| client_session(state, socket))
}

/// Pump queued frames to the socket, with keep-alive pings.
fn spawn_writer(
    mut sink: futures::stream::SplitSink<WebSocket, Message>,
    mut rx: mpsc::UnboundedReceiver<String>,
) -> tokio::task::JoinHandle<()> {
    tokio::spawn(async move {
        let mut ping = tokio::time::interval(PING_INTERVAL);
        ping.tick().await;
        loop {
            tokio::select! {
                frame = rx.recv() => match frame {
                    Some(text) => {
                        if sink.send(Message::Text(text.into())).await.is_err() {
                            break;
                        }
                    }
                    None => break,
                },
                _ = ping.tick() => {
                    if sink.send(Message::Ping(Vec::new().into())).await.is_err() {
                        break;
                    }
                }
            }
        }
        let _ = sink.close().await;
    })
}

async fn addin_session(state: Arc<AppState>, socket: WebSocket) {
    let (sink, mut stream) = socket.split();
    let (tx, rx) = mpsc::unbounded_channel();
    let writer = spawn_writer(sink, rx);
    let conn = state.hub.register_addin(tx);

    while let Some(Ok(msg)) = stream.next().await {
        match msg {
            Message::Text(text) => state.hub.addin_message(conn, text.as_str()),
            Message::Close(_) => break,
            _ => {}
        }
    }

    state.hub.remove_addin(conn);
    writer.abort();
}

async fn client_session(state: Arc<AppState>, socket: WebSocket) {
    let (sink, mut stream) = socket.split();
    let (tx, rx) = mpsc::unbounded_channel();
    let writer = spawn_writer(sink, rx);
    debug!("client connected");

    while let Some(Ok(msg)) = stream.next().await {
        match msg {
            Message::Text(text) => {
                if let Some(bridge_id) = state.hub.client_message(&tx, text.as_str()) {
                    let timeout = state.config.call_timeout;
                    let state = state.clone();
                    tokio::spawn(async move {
                        tokio::time::sleep(timeout).await;
                        state.hub.expire(bridge_id);
                    });
                }
            }
            Message::Close(_) => break,
            _ => {}
        }
    }

    drop(tx);
    let _ = writer.await;
    debug!("client disconnected");
}
