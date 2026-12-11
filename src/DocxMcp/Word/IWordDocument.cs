namespace DocxMcp.Word;

/// <summary>Kind of a top-level body block, as seen by the live mirror.</summary>
public enum BlockKind
{
    Paragraph,
    Table,
    /// <summary>Anything else at body level (content control, custom XML...).</summary>
    Other,
}

/// <summary>Character span [Start, End) of a block inside the Word document.</summary>
public readonly record struct WordSpan(int Start, int End);

/// <summary>How the Word window reacts after a change is pushed.</summary>
public enum WordFocus
{
    /// <summary>Leave selection and window untouched.</summary>
    None,
    /// <summary>Select the changed range and scroll it into view (default).</summary>
    Scroll,
    /// <summary>Scroll, then bring the Word window to the foreground (best effort:
    /// Windows may only flash the taskbar button).</summary>
    Front,
}

/// <summary>
/// A document open in a running Microsoft Word instance.
/// Platform-neutral so the live mirror can be unit-tested with a fake;
/// the real implementation is <see cref="Com.ComWordDocument"/> (Windows only).
/// </summary>
public interface IWordDocument : IDisposable
{
    /// <summary>Full path as Word reports it (Document.FullName).</summary>
    string FullName { get; }

    /// <summary>Whole document as a Flat OPC package (Document.WordOpenXML).</summary>
    string ReadFlatOpc();

    /// <summary>
    /// Character spans of the first <paramref name="kinds"/>.Count top-level blocks,
    /// walking the body from its start. <paramref name="kinds"/> describes the blocks
    /// Word is expected to hold (paragraph or table).
    /// </summary>
    IReadOnlyList<WordSpan> GetBlockSpans(IReadOnlyList<BlockKind> kinds);

    /// <summary>Replace the span with the body of a Flat OPC package (Range.InsertXML).</summary>
    void ReplaceSpan(WordSpan span, string flatOpc);

    /// <summary>Delete the span.</summary>
    void DeleteSpan(WordSpan span);

    /// <summary>
    /// Replace the characters of the span with plain text (Range.Text): Word keeps the
    /// formatting in place and, with Track Changes on, records a word-level revision.
    /// </summary>
    void SetText(WordSpan span, string text);

    /// <summary>Replace the whole main story with a Flat OPC package.</summary>
    void ReplaceAll(string flatOpc);

    /// <summary>Select / scroll to / activate according to <paramref name="focus"/>.</summary>
    void Focus(WordSpan span, WordFocus focus);

    /// <summary>Document.TrackRevisions.</summary>
    bool TrackRevisions { get; set; }

    /// <summary>Group the following edits into one entry of Word's undo stack.</summary>
    void BeginUndoRecord(string name);

    /// <summary>Close the undo group opened by <see cref="BeginUndoRecord"/>.</summary>
    void EndUndoRecord();

    /// <summary>Document.Save().</summary>
    void Save();
}

/// <summary>Entry point to a running Word instance.</summary>
public interface IWordAutomation
{
    /// <summary>
    /// Find <paramref name="path"/> among the documents open in Word. If it is not open,
    /// open it when <paramref name="openIfNeeded"/> is true (starting Word if needed),
    /// otherwise return null.
    /// </summary>
    IWordDocument? Attach(string path, bool openIfNeeded);
}

/// <summary>Word's document no longer matches the expected block structure.</summary>
public sealed class WordMirrorDivergedException(string message) : Exception(message);
