namespace DocxMcp.Word;

/// <summary>Kind of a top-level body block, as seen by the live mirror.</summary>
public enum BlockKind
{
    Paragraph,
    Table,
    /// <summary>Anything else at body level (content control, custom XML...).</summary>
    Other,
}

/// <summary>
/// Where to put Word's selection: top-level blocks [StartBlock, EndBlock), or, when
/// <see cref="CharStart"/> is set, characters [CharStart, CharEnd) of block StartBlock.
/// StartBlock == EndBlock means a caret at the start of that block (or at the end of
/// the document when StartBlock is past the last block).
/// </summary>
public readonly record struct WordTarget(int StartBlock, int EndBlock, int? CharStart = null, int? CharEnd = null);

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
/// A document open in a running Microsoft Word instance, addressed by top-level
/// body blocks (paragraphs and tables) rather than character positions, so that the
/// same live mirror drives Word through COM (Windows) or through the Office.js
/// add-in (Windows, Mac, Word on the web).
///
/// <c>kinds</c> describes the blocks Word is expected to hold, from the start of the
/// body, at least up to the blocks addressed. Implementations throw
/// <see cref="WordMirrorDivergedException"/> when Word does not match.
/// </summary>
public interface IWordDocument : IDisposable
{
    /// <summary>Full path or URL as Word reports it.</summary>
    string FullName { get; }

    /// <summary>Whole document as a Flat OPC package.</summary>
    string ReadFlatOpc();

    /// <summary>Replace blocks [start, end) with the body of a Flat OPC package.</summary>
    void ReplaceBlocks(IReadOnlyList<BlockKind> kinds, int start, int end, string flatOpc);

    /// <summary>Delete blocks [start, end).</summary>
    void DeleteBlocks(IReadOnlyList<BlockKind> kinds, int start, int end);

    /// <summary>
    /// Replace characters [charStart, charEnd) of paragraph <paramref name="block"/> with
    /// plain text: Word keeps the formatting in place and, with Track Changes on,
    /// records a word-level revision. Returns false when the backend cannot address
    /// characters (the caller then replaces the whole block).
    /// </summary>
    bool TrySetText(IReadOnlyList<BlockKind> kinds, int block, int charStart, int charEnd, string text);

    /// <summary>Replace the whole main story with a Flat OPC package.</summary>
    void ReplaceAll(string flatOpc);

    /// <summary>Select / scroll to / activate according to <paramref name="focus"/>.</summary>
    void Focus(IReadOnlyList<BlockKind> kinds, WordTarget target, WordFocus focus);

    /// <summary>Track Changes on the document.</summary>
    bool TrackRevisions { get; set; }

    /// <summary>Group the following edits into one entry of Word's undo stack (when supported).</summary>
    void BeginUndoRecord(string name);

    /// <summary>Close the undo group opened by <see cref="BeginUndoRecord"/>.</summary>
    void EndUndoRecord();

    /// <summary>Save the document in Word.</summary>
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
