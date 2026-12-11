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

    public void ReplaceBlocks(IReadOnlyList<BlockKind> kinds, int start, int end, string flatOpc) => ComThread.Run(() =>
    {
        var span = SpanOf(kinds, start, end);
        using var range = Doc.GetObject("Range", span.Start, span.End);
        range.Call("InsertXML", flatOpc);
    });

    public void DeleteBlocks(IReadOnlyList<BlockKind> kinds, int start, int end) => ComThread.Run(() =>
    {
        var span = SpanOf(kinds, start, end);
        using var range = Doc.GetObject("Range", span.Start, span.End);
        range.Call("Delete");
    });

    public bool TrySetText(IReadOnlyList<BlockKind> kinds, int block, int charStart, int charEnd, string text) => ComThread.Run(() =>
    {
        var origin = SpanOf(kinds, block, block + 1).Start;
        using var range = Doc.GetObject("Range", origin + charStart, origin + charEnd);
        range.Set("Text", text);
        return true;
    });

    public void ReplaceAll(string flatOpc) => ComThread.Run(() =>
    {
        using var content = Doc.GetObject("Content");
        content.Call("InsertXML", flatOpc);
    });

    public void Focus(IReadOnlyList<BlockKind> kinds, WordTarget target, WordFocus focus) => ComThread.Run(() =>
    {
        if (focus == WordFocus.None)
            return;

        (int Start, int End) span;
        if (target.CharStart is int cs)
        {
            var origin = SpanOf(kinds, target.StartBlock, target.StartBlock + 1).Start;
            span = (origin + cs, origin + (target.CharEnd ?? cs));
        }
        else if (target.EndBlock > target.StartBlock)
        {
            span = SpanOf(kinds, target.StartBlock, target.EndBlock);
        }
        else
        {
            var at = target.StartBlock < kinds.Count
                ? SpanOf(kinds, target.StartBlock, target.StartBlock + 1).Start
                : kinds.Count == 0 ? 0 : SpanOf(kinds, kinds.Count - 1, kinds.Count).End - 1;
            span = (at, at);
        }

        using var scope = new ComScope();
        var range = scope.Get(Doc, "Range", span.Start, span.End);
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

    /// <summary>
    /// Character span of blocks [start, end), found by walking the body from its
    /// start: each block is measured from the position where the previous one ended
    /// (Range(pos,pos).Paragraphs(1) or .Tables(1)), so paragraphs inside tables are
    /// never mistaken for top-level ones. Runs on the COM thread.
    /// </summary>
    private (int Start, int End) SpanOf(IReadOnlyList<BlockKind> kinds, int start, int end)
    {
        if (start < 0 || end > kinds.Count || end <= start)
            throw new ArgumentOutOfRangeException(nameof(start), $"Invalid block range [{start},{end}).");

        using var scope = new ComScope();
        var content = scope.Get(Doc, "Content");
        var pos = content.GetInt("Start");
        var storyEnd = content.GetInt("End");
        var spanStart = 0;

        for (var i = 0; i < end; i++)
        {
            if (pos >= storyEnd)
                throw new WordMirrorDivergedException("Word holds fewer blocks than expected.");

            using var blockScope = new ComScope();
            var at = blockScope.Get(Doc, "Range", pos, pos);
            DispatchObject blockRange;
            switch (kinds[i])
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
                    throw new WordMirrorDivergedException($"Block kind {kinds[i]} cannot be located in Word.");
            }

            var bStart = blockRange.GetInt("Start");
            var bEnd = blockRange.GetInt("End");
            if (bEnd <= pos || bStart > pos)
                throw new WordMirrorDivergedException($"Unexpected block span [{bStart},{bEnd}) at position {pos}.");
            if (i == start)
                spanStart = pos;
            pos = bEnd;
        }
        return (spanStart, pos);
    }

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
