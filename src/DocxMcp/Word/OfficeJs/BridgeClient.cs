using System.Buffers;
using System.Net.Security;
using System.Net.WebSockets;
using System.Security.Cryptography.X509Certificates;
using System.Text;
using System.Text.Json;

namespace DocxMcp.Word.OfficeJs;

/// <summary>A call the Word add-in (or the bridge) answered with an error.</summary>
public sealed class WordBridgeException(string code, string message) : InvalidOperationException(message)
{
    public string Code { get; } = code;
}

/// <summary>Channel to the docx-word-bridge: one call in flight at a time.</summary>
public interface IBridgeTransport : IDisposable
{
    /// <summary>Send a request and return its <c>result</c> (a clone, safe to keep).</summary>
    JsonElement Call(string? document, string method, Action<Utf8JsonWriter>? writeParams);
}

/// <summary>
/// JSON-RPC client of docx-word-bridge's <c>/client</c> endpoint over a WebSocket,
/// synchronous because <see cref="IWordDocument"/> is. Starts the bridge when it is
/// not running and reconnects after any failure.
/// </summary>
public sealed class BridgeClient(BridgeSettings settings) : IBridgeTransport
{
    private static readonly TimeSpan ConnectTimeout = TimeSpan.FromSeconds(5);
    private static readonly TimeSpan LaunchWait = TimeSpan.FromSeconds(10);

    private readonly Lock _lock = new();
    private static readonly TimeSpan RelaunchDelay = TimeSpan.FromSeconds(30);

    private ClientWebSocket? _socket;
    private long _nextId;
    private DateTime _lastLaunch = DateTime.MinValue;

    public JsonElement Call(string? document, string method, Action<Utf8JsonWriter>? writeParams)
    {
        lock (_lock)
        {
            try
            {
                return CallLocked(document, method, writeParams);
            }
            catch (Exception ex) when (ex is WebSocketException or IOException or OperationCanceledException)
            {
                Drop();
                throw new WordBridgeException("bridge", $"Lost the connection to docx-word-bridge: {ex.Message}");
            }
        }
    }

    private JsonElement CallLocked(string? document, string method, Action<Utf8JsonWriter>? writeParams)
    {
        var socket = EnsureConnected();
        var id = ++_nextId;

        var buffer = new ArrayBufferWriter<byte>();
        using (var w = new Utf8JsonWriter(buffer))
        {
            w.WriteStartObject();
            w.WriteString("type", document is null ? "list" : "call");
            w.WriteNumber("id", id);
            if (document is not null)
            {
                w.WriteString("document", document);
                w.WriteString("method", method);
                w.WritePropertyName("params");
                w.WriteStartObject();
                writeParams?.Invoke(w);
                w.WriteEndObject();
            }
            w.WriteEndObject();
        }

        using var cts = new CancellationTokenSource(settings.CallTimeout);
        socket.SendAsync(buffer.WrittenMemory, WebSocketMessageType.Text, true, cts.Token).AsTask().GetAwaiter().GetResult();

        while (true)
        {
            using var reply = Receive(socket, cts.Token);
            var root = reply.RootElement;
            if (!root.TryGetProperty("id", out var replyId) || replyId.ValueKind != JsonValueKind.Number || replyId.GetInt64() != id)
                continue; // stale answer to a call that timed out on our side

            var type = root.TryGetProperty("type", out var t) ? t.GetString() : null;
            if (type == "result")
                return root.TryGetProperty("result", out var result) ? result.Clone() : default;

            var error = root.TryGetProperty("error", out var e) ? e : default;
            var code = error.ValueKind == JsonValueKind.Object && error.TryGetProperty("code", out var c) ? c.GetString() ?? "" : "";
            var message = error.ValueKind == JsonValueKind.Object && error.TryGetProperty("message", out var m) ? m.GetString() ?? "" : "Unknown bridge error.";
            if (code == "diverged")
                throw new WordMirrorDivergedException(message);
            throw new WordBridgeException(code, message);
        }
    }

    private static JsonDocument Receive(ClientWebSocket socket, CancellationToken ct)
    {
        using var stream = new MemoryStream();
        var chunk = ArrayPool<byte>.Shared.Rent(64 * 1024);
        try
        {
            while (true)
            {
                var r = socket.ReceiveAsync(chunk.AsMemory(), ct).AsTask().GetAwaiter().GetResult();
                if (r.MessageType == WebSocketMessageType.Close)
                    throw new WebSocketException("docx-word-bridge closed the connection.");
                stream.Write(chunk, 0, r.Count);
                if (r.EndOfMessage)
                    break;
            }
        }
        finally
        {
            ArrayPool<byte>.Shared.Return(chunk);
        }
        return JsonDocument.Parse(stream.ToArray());
    }

    private ClientWebSocket EnsureConnected()
    {
        if (_socket is { State: WebSocketState.Open })
            return _socket;
        Drop();

        if (TryConnect(out var socket, out _))
            return _socket = socket!;

        // Not running: start it (at most every 30 s, the poller calls often) and wait.
        if (DateTime.UtcNow - _lastLaunch < RelaunchDelay)
            throw new WordBridgeException("bridge_unreachable", $"docx-word-bridge is not reachable on {settings.Url}.");
        _lastLaunch = DateTime.UtcNow;
        if (!settings.TryLaunch())
            throw new WordBridgeException("bridge_not_found",
                "docx-word-bridge is not running and its binary was not found (set DOCX_WORD_BRIDGE_PATH).");

        var deadline = DateTime.UtcNow + LaunchWait;
        string? lastError = null;
        while (DateTime.UtcNow < deadline)
        {
            Thread.Sleep(250);
            if (TryConnect(out socket, out lastError))
                return _socket = socket!;
        }
        throw new WordBridgeException("bridge_unreachable",
            $"docx-word-bridge did not accept connections on {settings.Url} ({lastError}). " +
            "If it never ran on this machine, run `docx-word-bridge cert install` once.");
    }

    private bool TryConnect(out ClientWebSocket? socket, out string? error)
    {
        socket = null;
        error = null;
        // The bridge creates the token on start: read it on each attempt.
        var token = settings.ReadToken();
        if (token is null)
        {
            error = $"no token in {settings.TokenPath} yet";
            return false;
        }

        var ws = new ClientWebSocket();
        ws.Options.SetRequestHeader("Authorization", $"Bearer {token}");
        ws.Options.KeepAliveInterval = TimeSpan.FromSeconds(20);
        if (settings.Url.Scheme == "wss")
            ws.Options.RemoteCertificateValidationCallback = ValidateBridgeCertificate;

        try
        {
            using var cts = new CancellationTokenSource(ConnectTimeout);
            ws.ConnectAsync(settings.Url, cts.Token).GetAwaiter().GetResult();
            socket = ws;
            return true;
        }
        catch (Exception ex) when (ex is WebSocketException or IOException or OperationCanceledException or HttpRequestException)
        {
            ws.Dispose();
            error = ex.Message;
            return false;
        }
    }

    /// <summary>
    /// Accept the system trust store, or the bridge's own local CA (ca.pem), so that
    /// docx-mcp works even before the CA is trusted system-wide.
    /// </summary>
    private bool ValidateBridgeCertificate(object sender, X509Certificate? certificate, X509Chain? chain, SslPolicyErrors errors)
    {
        if (errors == SslPolicyErrors.None)
            return true;
        if (certificate is null || (errors & (SslPolicyErrors.RemoteCertificateNameMismatch | SslPolicyErrors.RemoteCertificateNotAvailable)) != 0)
            return false;
        if (!File.Exists(settings.CaPath))
            return false;

        try
        {
            using var ca = X509Certificate2.CreateFromPemFile(settings.CaPath);
            using var leaf = X509CertificateLoader.LoadCertificate(certificate.GetRawCertData());
            using var custom = new X509Chain();
            custom.ChainPolicy.TrustMode = X509ChainTrustMode.CustomRootTrust;
            custom.ChainPolicy.CustomTrustStore.Add(ca);
            custom.ChainPolicy.RevocationMode = X509RevocationMode.NoCheck;
            return custom.Build(leaf);
        }
        catch (Exception)
        {
            return false;
        }
    }

    private void Drop()
    {
        _socket?.Dispose();
        _socket = null;
    }

    public void Dispose()
    {
        lock (_lock)
            Drop();
    }
}
