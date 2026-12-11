using System.Runtime.Versioning;

namespace DocxMcp.Word.Com;

/// <summary>Reaches the user's running Microsoft Word through COM (Windows only).</summary>
[SupportedOSPlatform("windows")]
public sealed class ComWordAutomation : IWordAutomation
{
    public IWordDocument? Attach(string path, bool openIfNeeded)
    {
        var fullPath = Path.GetFullPath(path);
        return ComThread.Run<IWordDocument?>(() =>
        {
            var app = GetApplication(start: openIfNeeded);
            if (app is null)
                return null;

            try
            {
                var doc = FindDocument(app, fullPath);
                if (doc is null)
                {
                    if (!openIfNeeded)
                    {
                        app.Dispose();
                        return null;
                    }
                    if (!File.Exists(fullPath))
                        throw new FileNotFoundException($"File not found: {fullPath}");
                    using var docs = app.GetObject("Documents");
                    doc = docs.GetObject("Open", fullPath);
                }

                app.Set("Visible", true);
                return new ComWordDocument(app, doc);
            }
            catch
            {
                app.Dispose();
                throw;
            }
        });
    }

    /// <summary>Running Word (ROT, then window lookup), or a new one if <paramref name="start"/>.</summary>
    private static DispatchObject? GetApplication(bool start)
    {
        var hr = OleNative.CLSIDFromProgID("Word.Application", out var clsid);
        if (hr < 0)
            throw new ComCallException("Microsoft Word (desktop) is not installed: Word.Application is not registered.", hr);

        hr = OleNative.GetActiveObject(clsid, 0, out var unknown);
        if (hr >= 0 && unknown != 0)
        {
            try { return DispatchObject.FromUnknown(unknown); }
            finally { OleNative.Release(unknown); }
        }

        var viaWindow = WordWindowLocator.FindApplication();
        if (viaWindow is not null || !start)
            return viaWindow;

        hr = OleNative.CoCreateInstance(clsid, 0, OleNative.CLSCTX_LOCAL_SERVER, OleNative.IID_IDispatch, out var dispatch);
        if (hr < 0 || dispatch == 0)
            throw new ComCallException($"Could not start Microsoft Word (0x{hr:X8}).", hr);
        return DispatchObject.Attach(dispatch);
    }

    private static DispatchObject? FindDocument(DispatchObject app, string fullPath)
    {
        using var docs = app.GetObject("Documents");
        var count = docs.GetInt("Count");
        for (var i = 1; i <= count; i++)
        {
            var doc = docs.GetObject("Item", i);
            if (SamePath(doc.GetString("FullName"), fullPath))
                return doc;
            doc.Dispose();
        }
        return null;
    }

    internal static bool SamePath(string wordFullName, string fullPath)
    {
        if (string.IsNullOrEmpty(wordFullName))
            return false;
        // Documents synced by OneDrive report an https URL: never equal to a local path.
        if (wordFullName.Contains("://", StringComparison.Ordinal))
            return false;
        try
        {
            return string.Equals(Path.GetFullPath(wordFullName), fullPath, StringComparison.OrdinalIgnoreCase);
        }
        catch (ArgumentException)
        {
            return false;
        }
    }
}

/// <summary>A document open in Word, driven through its object model.</summary>
[SupportedOSPlatform("windows")]
public sealed class ComWordDocument : IWordDocument
{
    private DispatchObject? _app;
    private DispatchObject? _doc;

    internal ComWordDocument(DispatchObject app, DispatchObject doc)
    {
        _app = app;
        _doc = doc;
        FullName = doc.GetString("FullName");
    }

    public string FullName { get; }

    private DispatchObject App => _app ?? throw new ObjectDisposedException(nameof(ComWordDocument));
    private DispatchObject Doc => _doc ?? throw new ObjectDisposedException(nameof(ComWordDocument));

    public string ReadFlatOpc() => ComThread.Run(() => Doc.GetString("WordOpenXML"));

    public IReadOnlyList<WordSpan> GetBlockSpans(IReadOnlyList<BlockKind> kinds) => ComThread.Run(() =>
    {
        var spans = new List<WordSpan>(kinds.Count);
        using var scope = new ComScope();
        var content = scope.Get(Doc, "Content");
        var pos = content.GetInt("Start");
        var storyEnd = content.GetInt("End");

        foreach (var kind in kinds)
        {
            if (pos >= storyEnd)
                throw new WordMirrorDivergedException("Word holds fewer blocks than expected.");

            // Each block is released as soon as it is measured.
            using var blockScope = new ComScope();
            var at = blockScope.Get(Doc, "Range", pos, pos);
            DispatchObject blockRange;
            switch (kind)
            {
                case BlockKind.Table:
                {
                    var tables = blockScope.Get(at, "Tables");
                    if (tables.GetInt("Count") == 0)
                        throw new WordMirrorDivergedException($"Expected a table at position {pos}.");
                    var table = blockScope.Get(tables, "Item", 1);
                    blockRange = blockScope.Get(table, "Range");
                    break;
                }
                case BlockKind.Paragraph:
                {
                    var paragraphs = blockScope.Get(at, "Paragraphs");
                    var paragraph = blockScope.Get(paragraphs, "Item", 1);
                    blockRange = blockScope.Get(paragraph, "Range");
                    break;
                }
                default:
                    throw new WordMirrorDivergedException($"Block kind {kind} cannot be located in Word.");
            }

            var start = blockRange.GetInt("Start");
            var end = blockRange.GetInt("End");
            if (end <= pos || start > pos)
                throw new WordMirrorDivergedException($"Unexpected block span [{start},{end}) at position {pos}.");
            spans.Add(new WordSpan(pos, end));
            pos = end;
        }
        return (IReadOnlyList<WordSpan>)spans;
    });

    public void ReplaceSpan(WordSpan span, string flatOpc) => ComThread.Run(() =>
    {
        using var range = Doc.GetObject("Range", span.Start, span.End);
        range.Call("InsertXML", flatOpc);
    });

    public void DeleteSpan(WordSpan span) => ComThread.Run(() =>
    {
        using var range = Doc.GetObject("Range", span.Start, span.End);
        range.Call("Delete");
    });

    public void SetText(WordSpan span, string text) => ComThread.Run(() =>
    {
        using var range = Doc.GetObject("Range", span.Start, span.End);
        range.Set("Text", text);
    });

    public void ReplaceAll(string flatOpc) => ComThread.Run(() =>
    {
        using var content = Doc.GetObject("Content");
        content.Call("InsertXML", flatOpc);
    });

    public void Focus(WordSpan span, WordFocus focus) => ComThread.Run(() =>
    {
        if (focus == WordFocus.None)
            return;

        using var scope = new ComScope();
        var end = Math.Max(span.Start, span.End);
        var range = scope.Get(Doc, "Range", span.Start, end);
        var window = scope.Get(Doc, "ActiveWindow");
        range.Call("Select");
        window.Call("ScrollIntoView", range, true);

        if (focus != WordFocus.Front)
            return;

        Doc.Call("Activate");
        App.Call("Activate");
        try
        {
            var hwnd = (nint)Convert.ToInt64(window.Get("Hwnd"));
            if (hwnd != 0)
            {
                if (OleNative.IsIconic(hwnd))
                    OleNative.ShowWindow(hwnd, OleNative.SW_RESTORE);
                OleNative.SetForegroundWindow(hwnd);
            }
        }
        catch (ComCallException)
        {
            // Window.Hwnd needs Word 2013+; Activate() above is enough otherwise.
        }
    });

    public bool TrackRevisions
    {
        get => ComThread.Run(() => Doc.GetBool("TrackRevisions"));
        set => ComThread.Run(() => Doc.Set("TrackRevisions", value));
    }

    public void BeginUndoRecord(string name) => ComThread.Run(() =>
    {
        using var undo = App.GetObject("UndoRecord");
        if (!undo.GetBool("IsRecordingCustomRecord"))
            undo.Call("StartCustomRecord", name.Length > 64 ? name[..64] : name);
    });

    public void EndUndoRecord() => ComThread.Run(() =>
    {
        using var undo = App.GetObject("UndoRecord");
        if (undo.GetBool("IsRecordingCustomRecord"))
            undo.Call("EndCustomRecord");
    });

    public void Save() => ComThread.Run(() => Doc.Call("Save"));

    public void Dispose()
    {
        var doc = _doc;
        var app = _app;
        _doc = null;
        _app = null;
        if (doc is null && app is null)
            return;
        ComThread.Run(() =>
        {
            doc?.Dispose();
            app?.Dispose();
        });
    }
}
