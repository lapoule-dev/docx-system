//! End-to-end: a fake add-in and a fake client over real WebSockets.

use std::time::Duration;

use docx_word_bridge::config::BridgeConfig;
use docx_word_bridge::server::serve_plain;
use futures::{SinkExt, StreamExt};
use serde_json::{json, Value};
use tokio_tungstenite::tungstenite::client::IntoClientRequest;
use tokio_tungstenite::tungstenite::http::HeaderValue;
use tokio_tungstenite::tungstenite::Message;

const TOKEN: &str = "0123456789abcdef0123456789abcdef";
const ORIGIN: &str = "https://docx.lapoule.dev";

async fn start(timeout: Duration) -> u16 {
    let listener = tokio::net::TcpListener::bind("127.0.0.1:0").await.unwrap();
    let port = listener.local_addr().unwrap().port();
    tokio::spawn(serve_plain(
        listener,
        BridgeConfig {
            port,
            tls: None,
            allowed_origins: vec![ORIGIN.to_string()],
            token: TOKEN.to_string(),
            call_timeout: timeout,
        },
    ));
    port
}

type Ws = tokio_tungstenite::WebSocketStream<tokio_tungstenite::MaybeTlsStream<tokio::net::TcpStream>>;

async fn connect(port: u16, path: &str, headers: &[(&str, &str)]) -> Result<Ws, String> {
    let mut req = format!("ws://127.0.0.1:{port}{path}").into_client_request().unwrap();
    for &(k, v) in headers {
        let name = tokio_tungstenite::tungstenite::http::HeaderName::from_bytes(k.as_bytes()).unwrap();
        req.headers_mut().insert(name, HeaderValue::from_str(v).unwrap());
    }
    tokio_tungstenite::connect_async(req).await.map(|(ws, _)| ws).map_err(|e| e.to_string())
}

async fn send(ws: &mut Ws, v: Value) {
    ws.send(Message::Text(v.to_string().into())).await.unwrap();
}

async fn recv(ws: &mut Ws) -> Value {
    loop {
        let msg = tokio::time::timeout(Duration::from_secs(5), ws.next()).await.expect("timeout").unwrap().unwrap();
        if let Message::Text(t) = msg {
            return serde_json::from_str(t.as_str()).unwrap();
        }
    }
}

#[tokio::test]
async fn client_call_reaches_the_addin_and_comes_back() {
    let port = start(Duration::from_secs(30)).await;

    let mut addin = connect(port, "/addin", &[("origin", ORIGIN)]).await.unwrap();
    send(&mut addin, json!({"type": "hello", "document": {"url": "C:\\Docs\\a.docx", "name": "a.docx"}, "version": "1"})).await;

    let auth = format!("Bearer {TOKEN}");
    let mut client = connect(port, "/client", &[("authorization", &auth)]).await.unwrap();

    // list (retry until the hello has been processed)
    let mut docs = Value::Null;
    for _ in 0..20 {
        send(&mut client, json!({"type": "list", "id": 1})).await;
        let r = recv(&mut client).await;
        docs = r["result"]["documents"].clone();
        if docs.as_array().map(|a| !a.is_empty()).unwrap_or(false) {
            break;
        }
        tokio::time::sleep(Duration::from_millis(50)).await;
    }
    assert_eq!(docs[0]["url"], "C:\\Docs\\a.docx");

    send(&mut client, json!({"type": "call", "id": 2, "document": "c:/docs/A.docx", "method": "readFlatOpc", "params": {}})).await;
    let call = recv(&mut addin).await;
    assert_eq!(call["method"], "readFlatOpc");
    send(&mut addin, json!({"type": "result", "id": call["id"], "result": {"flatOpc": "<pkg/>"}})).await;

    let answer = recv(&mut client).await;
    assert_eq!(answer["type"], "result");
    assert_eq!(answer["id"], 2);
    assert_eq!(answer["result"]["flatOpc"], "<pkg/>");
}

#[tokio::test]
async fn unanswered_calls_time_out() {
    let port = start(Duration::from_millis(200)).await;
    let mut addin = connect(port, "/addin", &[("origin", ORIGIN)]).await.unwrap();
    send(&mut addin, json!({"type": "hello", "document": {"url": "/d.docx"}})).await;
    tokio::time::sleep(Duration::from_millis(100)).await;

    let auth = format!("Bearer {TOKEN}");
    let mut client = connect(port, "/client", &[("authorization", &auth)]).await.unwrap();
    send(&mut client, json!({"type": "call", "id": "x", "document": "/d.docx", "method": "save"})).await;
    let answer = recv(&mut client).await;
    assert_eq!(answer["error"]["code"], "timeout");
}

#[tokio::test]
async fn foreign_origins_cannot_pose_as_the_addin() {
    let port = start(Duration::from_secs(5)).await;
    assert!(connect(port, "/addin", &[("origin", "https://evil.example")]).await.is_err());
    assert!(connect(port, "/addin", &[]).await.is_err());
}

#[tokio::test]
async fn clients_need_the_token_and_cannot_be_browsers() {
    let port = start(Duration::from_secs(5)).await;
    assert!(connect(port, "/client", &[]).await.is_err());
    assert!(connect(port, "/client", &[("authorization", "Bearer wrong")]).await.is_err());
    let auth = format!("Bearer {TOKEN}");
    assert!(connect(port, "/client", &[("authorization", &auth), ("origin", ORIGIN)]).await.is_err());
    assert!(connect(port, "/client", &[("authorization", &auth)]).await.is_ok());
}
