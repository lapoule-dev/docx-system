using System.Diagnostics;
using System.Text.Json;

namespace DocxMcp.Word.OfficeJs;

/// <summary>
/// Word driven through the docx-mcp Office.js add-in (website/src/lib/word-addin)
/// and the local docx-word-bridge. Works wherever the add-in runs: Word for
/// Windows, Word for Mac, Word on the web (on the machine running docx-mcp).
/// </summary>
public sealed class OfficeJsWordAutomation(IBridgeTransport bridge, TimeSpan? openWait = null) : IWordAutomation
{
    private readonly TimeSpan _openWait = openWait ?? TimeSpan.FromSeconds(60);

    public IWordDocument? Attach(string path, bool openIfNeeded)
    {
        var url = TryInfo(path);
        if (url is not null)
            return new OfficeJsWordDocument(bridge, url);
        if (!openIfNeeded)
            return null;

        if (!File.Exists(path))
            throw new FileNotFoundException($"'{path}' is not open in Word and does not exist on disk.", path);

        // Office.js cannot open a file by path: let the OS open it in Word, then wait
        // for the add-in's task pane to connect from that document.
        using (Process.Start(new ProcessStartInfo(path) { UseShellExecute = true })) { }

        var deadline = DateTime.UtcNow + _openWait;
        while (DateTime.UtcNow < deadline)
        {
            Thread.Sleep(1000);
            url = TryInfo(path);
            if (url is not null)
                return new OfficeJsWordDocument(bridge, url);
        }
        throw new WordBridgeException("not_connected",
            $"'{Path.GetFileName(path)}' was opened, but the docx-mcp add-in is not connected from it. " +
            "In Word, open Home > docx-mcp > Live mirror and keep the pane open, then retry.");
    }

    /// <summary>The document's url as the add-in reports it, or null when no add-in shows it.</summary>
    private string? TryInfo(string path)
    {
        try
        {
            var info = bridge.Call(path, "info", null);
            return info.TryGetProperty("url", out var url) && url.GetString() is { Length: > 0 } u ? u : path;
        }
        catch (WordBridgeException ex) when (ex.Code == "not_found")
        {
            return null;
        }
    }
}

/// <summary>One document, addressed through its add-in.</summary>
internal sealed class OfficeJsWordDocument(IBridgeTransport bridge, string url) : IWordDocument
{
    public string FullName => url;

    private JsonElement Call(string method, Action<Utf8JsonWriter>? writeParams = null) =>
        bridge.Call(url, method, writeParams);

    private static void WriteKinds(Utf8JsonWriter w, IReadOnlyList<BlockKind> kinds)
    {
        w.WriteStartArray("kinds");
        foreach (var kind in kinds)
            w.WriteStringValue(kind switch
            {
                BlockKind.Paragraph => "paragraph",
                BlockKind.Table => "table",
                _ => "other",
            });
        w.WriteEndArray();
    }

    public string ReadFlatOpc()
    {
        var result = Call("readFlatOpc");
        return result.TryGetProperty("flatOpc", out var x) && x.GetString() is { } s
            ? s
            : throw new WordBridgeException("bad_response", "readFlatOpc returned no package.");
    }

    public void ReplaceBlocks(IReadOnlyList<BlockKind> kinds, int start, int end, string flatOpc) =>
        Call("replaceBlocks", w =>
        {
            WriteKinds(w, kinds);
            w.WriteNumber("start", start);
            w.WriteNumber("end", end);
            w.WriteString("flatOpc", flatOpc);
        });

    public void DeleteBlocks(IReadOnlyList<BlockKind> kinds, int start, int end) =>
        Call("deleteBlocks", w =>
        {
            WriteKinds(w, kinds);
            w.WriteNumber("start", start);
            w.WriteNumber("end", end);
        });

    public bool TrySetText(IReadOnlyList<BlockKind> kinds, int block, int charStart, int charEnd, string text)
    {
        var result = Call("trySetText", w =>
        {
            WriteKinds(w, kinds);
            w.WriteNumber("block", block);
            w.WriteNumber("charStart", charStart);
            w.WriteNumber("charEnd", charEnd);
            w.WriteString("text", text);
        });
        return result.ValueKind == JsonValueKind.Object
            && result.TryGetProperty("applied", out var applied)
            && applied.ValueKind == JsonValueKind.True;
    }

    public void ReplaceAll(string flatOpc) => Call("replaceAll", w => w.WriteString("flatOpc", flatOpc));

    public void Focus(IReadOnlyList<BlockKind> kinds, WordTarget target, WordFocus focus)
    {
        if (focus == WordFocus.None)
            return;
        Call("focus", w =>
        {
            WriteKinds(w, kinds);
            w.WriteNumber("startBlock", target.StartBlock);
            w.WriteNumber("endBlock", target.EndBlock);
            if (target.CharStart is int cs)
            {
                w.WriteNumber("charStart", cs);
                w.WriteNumber("charEnd", target.CharEnd ?? cs);
            }
            w.WriteString("focus", focus == WordFocus.Front ? "front" : "scroll");
        });
    }

    public bool TrackRevisions
    {
        get
        {
            var result = Call("getTrackRevisions");
            return result.TryGetProperty("value", out var v) && v.ValueKind == JsonValueKind.True;
        }
        set => Call("setTrackRevisions", w => w.WriteBoolean("value", value));
    }

    // Office.js cannot group Word's undo stack: each pushed change is its own entry.
    public void BeginUndoRecord(string name) { }

    public void EndUndoRecord() { }

    public void Save() => Call("save");

    public void Dispose() { }
}
