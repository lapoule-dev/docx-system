using System.Buffers;
using System.Diagnostics;
using System.Net.WebSockets;
using System.Text;
using System.Text.Json;
using DocxMcp.Word;
using DocxMcp.Word.Live;
using DocxMcp.Word.OfficeJs;
using Xunit;

namespace DocxMcp.Tests.Word;

/// <summary>
/// Plays the add-in side of the protocol against a <see cref="FakeWordDocument"/>:
/// requests go through the same JSON as over the wire, and the fake answers like
/// the Office.js add-in (no character addressing).
/// </summary>
internal sealed class LoopbackAddin : IBridgeTransport
{
    public FakeWordDocument? Document { get; set; }
    public List<string> Methods { get; } = [];

    public JsonElement Call(string? document, string method, Action<Utf8JsonWriter>? writeParams)
    {
        var buffer = new ArrayBufferWriter<byte>();
        using (var w = new Utf8JsonWriter(buffer))
        {
            w.WriteStartObject();
            writeParams?.Invoke(w);
            w.WriteEndObject();
        }
        using var request = JsonDocument.Parse(buffer.WrittenMemory);
        var p = request.RootElement;

        if (Document is null || !string.Equals(document, Document.FullName, StringComparison.OrdinalIgnoreCase))
            throw new WordBridgeException("not_found", $"No add-in for {document}.");
        Methods.Add(method);

        object? result = method switch
        {
            "info" => new Dictionary<string, object> { ["url"] = Document.FullName },
            "readFlatOpc" => new Dictionary<string, object> { ["flatOpc"] = Document.ReadFlatOpc() },
            "replaceBlocks" => Do(() => Document.ReplaceBlocks(Kinds(p), p.GetProperty("start").GetInt32(),
                p.GetProperty("end").GetInt32(), p.GetProperty("flatOpc").GetString()!)),
            "deleteBlocks" => Do(() => Document.DeleteBlocks(Kinds(p), p.GetProperty("start").GetInt32(), p.GetProperty("end").GetInt32())),
            "trySetText" => new Dictionary<string, object> { ["applied"] = false },
            "replaceAll" => Do(() => Document.ReplaceAll(p.GetProperty("flatOpc").GetString()!)),
            "focus" => Do(() => Document.Focus(Kinds(p),
                new WordTarget(p.GetProperty("startBlock").GetInt32(), p.GetProperty("endBlock").GetInt32(),
                    p.TryGetProperty("charStart", out var cs) ? cs.GetInt32() : null,
                    p.TryGetProperty("charEnd", out var ce) ? ce.GetInt32() : null),
                p.GetProperty("focus").GetString() == "front" ? WordFocus.Front : WordFocus.Scroll)),
            "getTrackRevisions" => new Dictionary<string, object> { ["value"] = Document.TrackRevisions },
            "setTrackRevisions" => Do(() => Document.TrackRevisions = p.GetProperty("value").GetBoolean()),
            "save" => Do(Document.Save),
            _ => throw new WordBridgeException("unknown_method", method),
        };

        var json = JsonSerializer.Serialize(result, LoopbackJson.Default.DictionaryStringObject);
        using var doc = JsonDocument.Parse(json);
        return doc.RootElement.Clone();
    }

    private static Dictionary<string, object> Do(Action action)
    {
        action();
        return [];
    }

    private static List<BlockKind> Kinds(JsonElement p) =>
        p.GetProperty("kinds").EnumerateArray().Select(k => k.GetString() switch
        {
            "paragraph" => BlockKind.Paragraph,
            "table" => BlockKind.Table,
            _ => BlockKind.Other,
        }).ToList();

    public void Dispose() { }
}

[System.Text.Json.Serialization.JsonSerializable(typeof(Dictionary<string, object>))]
[System.Text.Json.Serialization.JsonSerializable(typeof(string))]
[System.Text.Json.Serialization.JsonSerializable(typeof(bool))]
internal partial class LoopbackJson : System.Text.Json.Serialization.JsonSerializerContext { }

public class OfficeJsBackendTests : IDisposable
{
    private const string Tenant = "t";
    private const string Session = "s1";
    private readonly string _dir = Path.Combine(Path.GetTempPath(), "word-officejs-" + Guid.NewGuid().ToString("N"));
    private readonly LoopbackAddin _addin = new();
    private readonly WordLiveMirror _mirror;
    private readonly string _path;

    public OfficeJsBackendTests()
    {
        Directory.CreateDirectory(_dir);
        _path = Path.Combine(_dir, "doc.docx");
        _mirror = new WordLiveMirror(new OfficeJsWordAutomation(_addin, TimeSpan.Zero), new MirrorStateStore(_dir));
    }

    public void Dispose()
    {
        if (Directory.Exists(_dir))
            Directory.Delete(_dir, recursive: true);
    }

    private FakeWordDocument Bind(byte[] session, byte[] inWord)
    {
        var word = new FakeWordDocument(_path, inWord) { SupportsSetText = false };
        _addin.Document = word;
        _mirror.Bind(Tenant, Session, _path, session, WordFocus.Scroll, trackChanges: true);
        return word;
    }

    [Fact]
    public void Bind_loads_the_session_through_the_addin()
    {
        var word = Bind(Docs.Make("new A", "new B"), Docs.Make("old"));

        Assert.Equal(["new A", "new B"], Docs.Texts(word.CurrentDocx()));
        Assert.True(word.TrackRevisions);
        Assert.Contains("replaceAll", _addin.Methods);
        Assert.Equal(0, word.OpenUndoRecords);
        Assert.False(_mirror.HasWordChanged(Tenant, Session));
    }

    [Fact]
    public void Text_edits_replace_the_block_since_the_addin_cannot_address_characters()
    {
        var word = Bind(Docs.Make("A", "B", "C"), Docs.Make("A", "B", "C"));

        var result = _mirror.Push(Tenant, Session, Docs.Make("A", "B edited", "C"));

        Assert.Equal(PushStatus.Pushed, result.Status);
        Assert.Contains("trySetText", _addin.Methods);
        Assert.Equal(1, word.ReplaceSpanCalls);
        Assert.Equal(0, word.ReplaceAllCalls);
        Assert.Equal(["A", "B edited", "C"], Docs.Texts(word.CurrentDocx()));
        Assert.Equal(WordFocus.Scroll, word.Focuses[^1].Focus);
    }

    [Fact]
    public void Deletions_and_saves_go_through_the_addin()
    {
        var word = Bind(Docs.Make("A", "B", "C"), Docs.Make("A", "B", "C"));

        Assert.Equal(PushStatus.Pushed, _mirror.Push(Tenant, Session, Docs.Make("A", "C")).Status);
        Assert.Equal(["A", "C"], Docs.Texts(word.CurrentDocx()));
        Assert.Equal(1, word.DeleteSpanCalls);

        _mirror.SaveInWord(Tenant, Session);
        Assert.True(word.Saved);
    }

    [Fact]
    public void Edits_made_in_Word_are_detected()
    {
        var word = Bind(Docs.Make("A", "B"), Docs.Make("A", "B"));
        word.UserEdits(1, "typed in Word");
        Assert.True(_mirror.HasWordChanged(Tenant, Session));
    }

    [Fact]
    public void A_document_without_addin_is_not_attached()
    {
        var automation = new OfficeJsWordAutomation(_addin, TimeSpan.Zero);
        Assert.Null(automation.Attach(Path.Combine(_dir, "other.docx"), openIfNeeded: false));
    }

    [Fact]
    public void Settings_follow_the_environment()
    {
        var settings = BridgeSettings.FromEnvironment();
        Assert.Equal("/client", settings.Url.AbsolutePath);
        Assert.EndsWith("token", settings.TokenPath);
    }
}

/// <summary>
/// End to end through the real docx-word-bridge binary (plain ws), with a
/// WebSocket client playing the add-in. Skipped when the binary is not built
/// (cargo build -p docx-word-bridge).
/// </summary>
public class OfficeJsBridgeEndToEndTests
{
    private static string? BridgeBinary()
    {
        var name = OperatingSystem.IsWindows() ? "docx-word-bridge.exe" : "docx-word-bridge";
        var root = Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "..", "..");
        return new[] { "debug", "release" }
            .Select(c => Path.GetFullPath(Path.Combine(root, "target", c, name)))
            .FirstOrDefault(File.Exists);
    }

    [Fact]
    public async Task BridgeClient_reaches_an_addin_through_the_bridge()
    {
        var binary = BridgeBinary();
        if (binary is null)
            return; // not built

        var dir = Path.Combine(Path.GetTempPath(), "word-bridge-" + Guid.NewGuid().ToString("N"));
        var port = 20000 + Random.Shared.Next(20000);
        var psi = new ProcessStartInfo(binary) { UseShellExecute = false, RedirectStandardError = true, RedirectStandardOutput = true };
        foreach (var a in new[] { "serve", "--insecure", "--port", port.ToString() })
            psi.ArgumentList.Add(a);
        psi.Environment["DOCX_WORD_BRIDGE_DIR"] = dir;
        using var bridge = Process.Start(psi)!;
        try
        {
            var settings = new BridgeSettings(dir, new Uri($"ws://127.0.0.1:{port}/client"), TimeSpan.FromSeconds(10));

            // Fake add-in.
            using var addin = new ClientWebSocket();
            addin.Options.SetRequestHeader("Origin", "https://docx.lapoule.dev");
            for (var i = 0; ; i++)
            {
                try
                {
                    await addin.ConnectAsync(new Uri($"ws://127.0.0.1:{port}/addin"), CancellationToken.None);
                    break;
                }
                catch (WebSocketException) when (i < 40)
                {
                    await Task.Delay(100);
                }
            }
            await Send(addin, """{"type":"hello","document":{"url":"C:\\Docs\\report.docx","name":"report.docx"}}""");
            await Task.Delay(200);

            using var cts = new CancellationTokenSource(TimeSpan.FromSeconds(30));
            var answering = Task.Run(async () =>
            {
                while (!cts.IsCancellationRequested)
                {
                    using var call = JsonDocument.Parse(await Receive(addin, cts.Token));
                    var id = call.RootElement.GetProperty("id").GetInt64();
                    var reply = call.RootElement.GetProperty("method").GetString() switch
                    {
                        "info" => $$$"""{"type":"result","id":{{{id}}},"result":{"url":"C:\\Docs\\report.docx"}}""",
                        "readFlatOpc" => $$$"""{"type":"result","id":{{{id}}},"result":{"flatOpc":"<pkg/>"}}""",
                        _ => $$$"""{"type":"error","id":{{{id}}},"error":{"code":"diverged","message":"Block 3 is a table"}}""",
                    };
                    await Send(addin, reply);
                }
            });

            await Task.Run(() =>
            {
                using var client = new BridgeClient(settings);
                var automation = new OfficeJsWordAutomation(client, TimeSpan.Zero);

                Assert.Null(automation.Attach("C:\\Docs\\other.docx", openIfNeeded: false));

                using var doc = automation.Attach("c:/docs/REPORT.docx", openIfNeeded: false);
                Assert.NotNull(doc);
                Assert.Equal("C:\\Docs\\report.docx", doc!.FullName);
                Assert.Equal("<pkg/>", doc.ReadFlatOpc());
                Assert.Throws<WordMirrorDivergedException>(() =>
                    doc.Focus([BlockKind.Paragraph], new WordTarget(0, 1), WordFocus.Scroll));
            });
            cts.Cancel();
        }
        finally
        {
            bridge.Kill();
            if (Directory.Exists(dir))
                Directory.Delete(dir, recursive: true);
        }
    }

    private static Task Send(ClientWebSocket ws, string text) =>
        ws.SendAsync(Encoding.UTF8.GetBytes(text), WebSocketMessageType.Text, true, CancellationToken.None);

    private static async Task<string> Receive(ClientWebSocket ws, CancellationToken ct)
    {
        var buffer = new byte[1 << 16];
        using var ms = new MemoryStream();
        while (true)
        {
            var r = await ws.ReceiveAsync(buffer, ct);
            ms.Write(buffer, 0, r.Count);
            if (r.EndOfMessage)
                return Encoding.UTF8.GetString(ms.ToArray());
        }
    }
}
