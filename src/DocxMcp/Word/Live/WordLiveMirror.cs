using DocxMcp.Helpers;
using Microsoft.Extensions.Logging;
using Microsoft.Extensions.Logging.Abstractions;

namespace DocxMcp.Word.Live;

public enum PushStatus
{
    /// <summary>The session is not mirrored into Word.</summary>
    NotBound,
    /// <summary>Word does not have the document open any more.</summary>
    NotOpen,
    /// <summary>Nothing changed in the body since the last push.</summary>
    NoChange,
    /// <summary>The change is now in Word.</summary>
    Pushed,
    /// <summary>The user edited the document in Word since the last push: nothing pushed.</summary>
    Conflict,
}

public sealed record PushResult(PushStatus Status, string? Mode = null, bool Verified = true, string? Message = null);

public sealed record BindResult(string DocumentPath, bool ContentReplaced, int Blocks);

/// <summary>
/// Mirrors a session into a document open in Microsoft Word, live.
///
/// The session (Open XML in memory + WAL in the storage server) stays the source
/// of truth. After each WAL entry, <see cref="Push"/> finds the smallest run of
/// top-level blocks that changed since the last push and replaces only that range
/// in Word (Range.InsertXML), inside one Word undo record, then moves Word's
/// selection onto it. If Word's structure no longer matches, or the result does
/// not read back as expected, the whole main story is replaced instead.
///
/// Edits made by the user in Word are detected by comparing Word's content hash
/// with the one recorded after the last push (<see cref="HasWordChanged"/>); they
/// enter the WAL through the external-change flow (sync_external_changes), after
/// which <see cref="ResetBaseline"/> records the new state without pushing it back.
/// </summary>
public sealed class WordLiveMirror
{
    private const string UndoName = "docx-mcp";
    private readonly IWordAutomation _word;
    private readonly MirrorStateStore _store;
    private readonly ILogger _logger;

    public WordLiveMirror(IWordAutomation word, MirrorStateStore store, ILogger<WordLiveMirror>? logger = null)
    {
        _word = word;
        _store = store;
        _logger = logger ?? NullLogger<WordLiveMirror>.Instance;
    }

    public MirrorState? GetState(string tenantId, string sessionId) => _store.Load(tenantId, sessionId);

    /// <summary>
    /// Open (or find) <paramref name="path"/> in Word and make it show the session.
    /// The file must exist on disk unless Word already has it open.
    /// </summary>
    public BindResult Bind(string tenantId, string sessionId, string path, byte[] sessionBytes,
        WordFocus focus, bool? trackChanges)
    {
        using var doc = _word.Attach(path, openIfNeeded: true)
            ?? throw new InvalidOperationException($"Microsoft Word could not open '{path}'.");

        if (trackChanges is bool track)
            doc.TrackRevisions = track;

        var wordBytes = FlatOpc.ToDocx(doc.ReadFlatOpc());
        var replaced = false;
        if (ContentHasher.ComputeContentHash(wordBytes) != ContentHasher.ComputeContentHash(sessionBytes))
        {
            doc.BeginUndoRecord(UndoName);
            try { doc.ReplaceAll(FlatOpc.FromDocx(sessionBytes)); }
            finally { doc.EndUndoRecord(); }
            wordBytes = FlatOpc.ToDocx(doc.ReadFlatOpc());
            replaced = true;
        }

        var blocks = BodyBlocks.FromBytes(sessionBytes);
        var state = new MirrorState
        {
            DocumentPath = doc.FullName,
            WordHash = ContentHasher.ComputeContentHash(wordBytes),
            Focus = focus,
            LastMessage = replaced ? "Session loaded into Word." : "Word already showed the session.",
        };
        Remember(state, blocks);
        _store.Save(tenantId, sessionId, state);

        TryFocus(doc, new WordSpan(0, 0), focus);
        return new BindResult(doc.FullName, replaced, blocks.Count);
    }

    /// <summary>Push the session state <paramref name="sessionBytes"/> into Word.</summary>
    public PushResult Push(string tenantId, string sessionId, byte[] sessionBytes)
    {
        var state = _store.Load(tenantId, sessionId);
        if (state is null)
            return new PushResult(PushStatus.NotBound);

        using var doc = _word.Attach(state.DocumentPath, openIfNeeded: false);
        if (doc is null)
            return Record(tenantId, sessionId, state, new PushResult(PushStatus.NotOpen,
                Message: $"'{state.DocumentPath}' is not open in Word any more. Run word_open again."));

        var before = FlatOpc.ToDocx(doc.ReadFlatOpc());
        if (ContentHasher.ComputeContentHash(before) != state.WordHash)
        {
            state.Diverged = true;
            return Record(tenantId, sessionId, state, new PushResult(PushStatus.Conflict,
                Message: "The document was edited in Word since the last push; the change is in the history " +
                         "but not in Word. Review with get_external_changes, then sync_external_changes."));
        }

        var blocks = BodyBlocks.FromBytes(sessionBytes);
        var window = BodyBlocks.Diff(state.Fingerprints, blocks.Select(b => b.Fingerprint).ToList());
        if (window is null)
            return new PushResult(PushStatus.NoChange);

        var raw = window.Value;
        var w = raw.Widen(state.Fingerprints.Count);
        string mode;
        byte[] after;
        WordSpan? focusSpan = null;
        doc.BeginUndoRecord(UndoName);
        try
        {
            if (TryTextEdit(doc, state, blocks, raw, out var textSpan))
            {
                mode = "text";
                focusSpan = textSpan;
            }
            else if (TryDelete(doc, state, raw, out var deleteSpan))
            {
                mode = "partial";
                focusSpan = deleteSpan;
            }
            else
            {
                mode = TryPartial(doc, state, sessionBytes, w) ? "partial" : "full";
            }

            after = FlatOpc.ToDocx(doc.ReadFlatOpc());
            if (mode != "full" && !SameText(after, blocks))
            {
                _logger.LogInformation("Partial push of session {SessionId} did not read back as expected; replacing the whole document.", sessionId);
                mode = "full";
            }
            if (mode == "full")
            {
                focusSpan = null;
                doc.ReplaceAll(FlatOpc.FromDocx(sessionBytes));
                after = FlatOpc.ToDocx(doc.ReadFlatOpc());
            }
        }
        finally
        {
            doc.EndUndoRecord();
        }

        var verified = SameText(after, blocks);
        Remember(state, blocks);
        state.WordHash = ContentHasher.ComputeContentHash(after);
        state.Diverged = false;

        if (focusSpan is { } span)
            TryFocus(doc, span, state.Focus);
        else
            FocusOnWindow(doc, state, w);

        return Record(tenantId, sessionId, state, new PushResult(PushStatus.Pushed, mode, verified,
            verified ? null : "Word shows the change, but its text differs slightly from the session (Word normalization)."));
    }

    /// <summary>True when the document was edited in Word since the last push or baseline.</summary>
    public bool HasWordChanged(string tenantId, string sessionId)
    {
        var state = _store.Load(tenantId, sessionId);
        if (state is null)
            return false;
        using var doc = _word.Attach(state.DocumentPath, openIfNeeded: false);
        if (doc is null)
            return false;
        var bytes = FlatOpc.ToDocx(doc.ReadFlatOpc());
        return ContentHasher.ComputeContentHash(bytes) != state.WordHash;
    }

    /// <summary>Word's current content as .docx bytes, or null when not open.</summary>
    public byte[]? ReadWordBytes(string tenantId, string sessionId)
    {
        var state = _store.Load(tenantId, sessionId);
        if (state is null)
            return null;
        using var doc = _word.Attach(state.DocumentPath, openIfNeeded: false);
        return doc is null ? null : FlatOpc.ToDocx(doc.ReadFlatOpc());
    }

    /// <summary>
    /// Record <paramref name="sessionBytes"/> (which already matches Word, e.g. after
    /// sync_external_changes) as the baseline, without pushing anything.
    /// </summary>
    public void ResetBaseline(string tenantId, string sessionId, byte[] sessionBytes)
    {
        var state = _store.Load(tenantId, sessionId);
        if (state is null)
            return;
        using var doc = _word.Attach(state.DocumentPath, openIfNeeded: false);
        Remember(state, BodyBlocks.FromBytes(sessionBytes));
        if (doc is not null)
            state.WordHash = ContentHasher.ComputeContentHash(FlatOpc.ToDocx(doc.ReadFlatOpc()));
        state.Diverged = false;
        state.LastMessage = "Baseline reset after external sync.";
        _store.Save(tenantId, sessionId, state);
    }

    public void SetFocus(string tenantId, string sessionId, WordFocus focus)
    {
        var state = _store.Load(tenantId, sessionId)
            ?? throw new InvalidOperationException($"Session '{sessionId}' is not mirrored into Word.");
        state.Focus = focus;
        _store.Save(tenantId, sessionId, state);
    }

    /// <summary>Document.Save() in Word.</summary>
    public void SaveInWord(string tenantId, string sessionId)
    {
        var state = _store.Load(tenantId, sessionId)
            ?? throw new InvalidOperationException($"Session '{sessionId}' is not mirrored into Word.");
        using var doc = _word.Attach(state.DocumentPath, openIfNeeded: false)
            ?? throw new InvalidOperationException($"'{state.DocumentPath}' is not open in Word.");
        doc.Save();
    }

    public void Unbind(string tenantId, string sessionId) => _store.Delete(tenantId, sessionId);

    // ── internals ──

    private static void Remember(MirrorState state, IReadOnlyList<BodyBlock> blocks)
    {
        state.Fingerprints = blocks.Select(b => b.Fingerprint).ToList();
        state.Kinds = blocks.Select(b => b.Kind).ToList();
        state.Shapes = blocks.Select(b => b.Shape).ToList();
        state.RunTexts = blocks.Select(b => b.RunTexts?.ToList()).ToList();
    }

    /// <summary>
    /// Only the text of one run of one plain paragraph changed (typically replace_text):
    /// set just those characters through Range.Text. Word keeps its own formatting and,
    /// with Track Changes on, records a word-level revision instead of a whole paragraph.
    /// </summary>
    private bool TryTextEdit(IWordDocument doc, MirrorState state, IReadOnlyList<BodyBlock> blocks,
        ChangeWindow w, out WordSpan span)
    {
        span = default;
        var i = w.Start;
        if (w.BeforeEnd != i + 1 || w.AfterEnd != i + 1)
            return false;
        if (state.Shapes.Count != state.Kinds.Count || state.RunTexts.Count != state.Kinds.Count)
            return false; // baseline written before shapes were recorded
        if (state.Kinds[i] != BlockKind.Paragraph || blocks[i].Kind != BlockKind.Paragraph)
            return false;
        if (state.Shapes[i] != blocks[i].Shape || state.RunTexts[i] is not { } oldRuns || blocks[i].RunTexts is not { } newRuns)
            return false;
        if (BodyBlocks.TextEdit(oldRuns, newRuns) is not { } edit)
            return false;
        if (state.Kinds.Take(i + 1).Any(k => k == BlockKind.Other))
            return false;

        try
        {
            var spans = doc.GetBlockSpans(state.Kinds.Take(i + 1).ToList());
            var origin = spans[i].Start;
            doc.SetText(new WordSpan(origin + edit.Start, origin + edit.End), edit.Text);
            span = new WordSpan(origin + edit.Start, origin + edit.Start + edit.Text.Length);
            return true;
        }
        catch (WordMirrorDivergedException ex)
        {
            _logger.LogInformation("Word structure diverged ({Reason}); not editing text in place.", ex.Message);
            return false;
        }
    }

    /// <summary>
    /// Blocks removed and nothing added, not at the end of the document: delete the
    /// range in Word (a real deletion, also as a tracked change).
    /// </summary>
    private bool TryDelete(IWordDocument doc, MirrorState state, ChangeWindow w, out WordSpan span)
    {
        span = default;
        if (!w.AfterEmpty || w.BeforeEmpty || w.BeforeEnd >= state.Kinds.Count)
            return false;
        if (state.Kinds.Take(w.BeforeEnd).Any(k => k == BlockKind.Other))
            return false;
        try
        {
            var spans = doc.GetBlockSpans(state.Kinds.Take(w.BeforeEnd).ToList());
            var start = spans[w.Start].Start;
            doc.DeleteSpan(new WordSpan(start, spans[w.BeforeEnd - 1].End));
            span = new WordSpan(start, start);
            return true;
        }
        catch (WordMirrorDivergedException ex)
        {
            _logger.LogInformation("Word structure diverged ({Reason}); not deleting in place.", ex.Message);
            return false;
        }
    }

    private bool TryPartial(IWordDocument doc, MirrorState state, byte[] sessionBytes, ChangeWindow w)
    {
        if (w.BeforeEmpty || state.Kinds.Take(w.BeforeEnd).Any(k => k == BlockKind.Other))
            return false;
        try
        {
            var spans = doc.GetBlockSpans(state.Kinds.Take(w.BeforeEnd).ToList());
            var span = new WordSpan(spans[w.Start].Start, spans[w.BeforeEnd - 1].End);
            if (w.AfterEmpty)
                doc.DeleteSpan(span);
            else
                doc.ReplaceSpan(span, FlatOpc.FragmentFromDocx(sessionBytes, w.Start, w.AfterEnd));
            return true;
        }
        catch (WordMirrorDivergedException ex)
        {
            _logger.LogInformation("Word structure diverged ({Reason}); falling back to a full replace.", ex.Message);
            return false;
        }
    }

    private void FocusOnWindow(IWordDocument doc, MirrorState state, ChangeWindow w)
    {
        if (state.Focus == WordFocus.None)
            return;
        try
        {
            var end = Math.Max(w.AfterEnd, w.Start + 1);
            if (state.Kinds.Count == 0 || state.Kinds.Take(end).Any(k => k == BlockKind.Other))
            {
                TryFocus(doc, new WordSpan(0, 0), state.Focus);
                return;
            }
            end = Math.Min(end, state.Kinds.Count);
            var spans = doc.GetBlockSpans(state.Kinds.Take(end).ToList());
            var first = spans[Math.Min(w.Start, spans.Count - 1)];
            TryFocus(doc, new WordSpan(first.Start, spans[^1].End), state.Focus);
        }
        catch (Exception ex) when (ex is WordMirrorDivergedException or InvalidOperationException)
        {
            _logger.LogDebug(ex, "Could not move Word's selection to the change.");
        }
    }

    private void TryFocus(IWordDocument doc, WordSpan span, WordFocus focus)
    {
        try { doc.Focus(span, focus); }
        catch (Exception ex) { _logger.LogDebug(ex, "Word focus failed."); }
    }

    private static bool SameText(byte[] wordBytes, IReadOnlyList<BodyBlock> expected)
    {
        var actual = BodyBlocks.FromBytes(wordBytes);
        if (actual.Count != expected.Count)
            return false;
        for (var i = 0; i < actual.Count; i++)
        {
            if (actual[i].Kind != expected[i].Kind || actual[i].Text != expected[i].Text)
                return false;
        }
        return true;
    }

    private PushResult Record(string tenantId, string sessionId, MirrorState state, PushResult result)
    {
        state.LastMessage = result.Message ?? $"{result.Status}{(result.Mode is null ? "" : $" ({result.Mode})")}";
        _store.Save(tenantId, sessionId, state);
        if (result.Status is PushStatus.Conflict or PushStatus.NotOpen)
            _logger.LogWarning("Word live push for session {SessionId}: {Message}", sessionId, result.Message);
        return result;
    }
}
