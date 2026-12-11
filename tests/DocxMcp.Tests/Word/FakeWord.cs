using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using DocxMcp.Word;
using DocxMcp.Word.Live;

namespace DocxMcp.Tests.Word;

/// <summary>Builds small .docx files: "TABLE:a|b" makes a 1x2 table, anything else a paragraph.</summary>
internal static class Docs
{
    public static byte[] Make(params string[] blocks)
    {
        using var ms = new MemoryStream();
        using (var doc = WordprocessingDocument.Create(ms, WordprocessingDocumentType.Document))
        {
            var main = doc.AddMainDocumentPart();
            var body = new Body();
            foreach (var b in blocks)
                body.Append(MakeBlock(b));
            body.Append(new SectionProperties());
            main.Document = new Document(body);
            main.Document.Save();
        }
        return ms.ToArray();
    }

    public static OpenXmlElement MakeBlock(string spec)
    {
        if (spec.StartsWith("TABLE:", StringComparison.Ordinal))
        {
            var row = new TableRow();
            foreach (var cell in spec["TABLE:".Length..].Split('|'))
                row.Append(new TableCell(new Paragraph(new Run(new Text(cell)))));
            return new Table(new TableProperties(), row);
        }
        if (spec.StartsWith("RUNS:", StringComparison.Ordinal))
        {
            // Odd runs are bold: "RUNS:Hello |world|!" → "Hello " + bold "world" + "!".
            var p = new Paragraph();
            var parts = spec["RUNS:".Length..].Split('|');
            for (var i = 0; i < parts.Length; i++)
            {
                var run = new Run();
                if (i % 2 == 1)
                    run.Append(new RunProperties(new Bold()));
                run.Append(new Text(parts[i]) { Space = SpaceProcessingModeValues.Preserve });
                p.Append(run);
            }
            return p;
        }
        return new Paragraph(new Run(new Text(spec) { Space = SpaceProcessingModeValues.Preserve }));
    }

    public static string[] Texts(byte[] docx) => BodyBlocks.FromBytes(docx).Select(b => b.Text).ToArray();
}

/// <summary>
/// In-memory stand-in for Word: keeps the body blocks and applies block-level
/// InsertXML / Delete and character-level text replacement.
/// </summary>
internal sealed class FakeWordDocument : IWordDocument
{
    private List<OpenXmlElement> _blocks = [];

    public FakeWordDocument(string fullName, byte[] docx)
    {
        FullName = fullName;
        Load(docx);
    }

    public string FullName { get; }
    public int ReplaceSpanCalls { get; private set; }
    public int DeleteSpanCalls { get; private set; }
    public int ReplaceAllCalls { get; private set; }
    public int SetTextCalls { get; private set; }
    public List<(WordTarget Target, WordFocus Focus)> Focuses { get; } = [];
    public int OpenUndoRecords { get; private set; }
    public int UndoRecords { get; private set; }
    public bool Saved { get; private set; }

    /// <summary>Simulates Word appending an empty paragraph after a range InsertXML.</summary>
    public bool AddEmptyParagraphOnPartialInsert { get; set; }

    /// <summary>Simulates a backend that cannot address characters (Office.js).</summary>
    public bool SupportsSetText { get; set; } = true;

    public bool TrackRevisions { get; set; }

    public byte[] CurrentDocx()
    {
        using var ms = new MemoryStream();
        using (var doc = WordprocessingDocument.Create(ms, WordprocessingDocumentType.Document))
        {
            var main = doc.AddMainDocumentPart();
            var body = new Body();
            foreach (var b in _blocks)
                body.Append(b.CloneNode(true));
            body.Append(new SectionProperties());
            main.Document = new Document(body);
            main.Document.Save();
        }
        return ms.ToArray();
    }

    /// <summary>The user types in Word.</summary>
    public void UserEdits(int blockIndex, string newText) =>
        _blocks[blockIndex] = Docs.MakeBlock(newText);

    public string ReadFlatOpc() => FlatOpc.FromDocx(CurrentDocx());

    private void Check(IReadOnlyList<BlockKind> kinds, int end)
    {
        for (var i = 0; i < end; i++)
        {
            if (i >= _blocks.Count)
                throw new WordMirrorDivergedException("fewer blocks");
            if (BodyBlocks.KindOf(_blocks[i]) != kinds[i])
                throw new WordMirrorDivergedException($"kind mismatch at {i}");
        }
    }

    public void ReplaceBlocks(IReadOnlyList<BlockKind> kinds, int start, int end, string flatOpc)
    {
        Check(kinds, end);
        ReplaceSpanCalls++;
        var inserted = BodyOf(flatOpc);
        if (AddEmptyParagraphOnPartialInsert)
            inserted.Add(new Paragraph());
        _blocks.RemoveRange(start, end - start);
        _blocks.InsertRange(start, inserted);
    }

    public void DeleteBlocks(IReadOnlyList<BlockKind> kinds, int start, int end)
    {
        Check(kinds, end);
        DeleteSpanCalls++;
        _blocks.RemoveRange(start, end - start);
    }

    public bool TrySetText(IReadOnlyList<BlockKind> kinds, int block, int charStart, int charEnd, string text)
    {
        if (!SupportsSetText)
            return false;
        Check(kinds, block + 1);
        SetTextCalls++;
        var at = 0;
        foreach (var t in _blocks[block].Descendants<Text>())
        {
            var len = t.Text.Length;
            if (charStart >= at && charEnd <= at + len)
            {
                t.Text = t.Text[..(charStart - at)] + text + t.Text[(charEnd - at)..];
                return true;
            }
            at += len;
        }
        throw new InvalidOperationException("Range crosses runs.");
    }

    public void ReplaceAll(string flatOpc)
    {
        ReplaceAllCalls++;
        _blocks = BodyOf(flatOpc);
    }

    public void Focus(IReadOnlyList<BlockKind> kinds, WordTarget target, WordFocus focus) =>
        Focuses.Add((target, focus));

    public void BeginUndoRecord(string name) => OpenUndoRecords++;

    public void EndUndoRecord()
    {
        OpenUndoRecords--;
        UndoRecords++;
    }

    public void Save() => Saved = true;

    public void Dispose() { }

    private void Load(byte[] docx)
    {
        using var ms = new MemoryStream(docx, writable: false);
        using var doc = WordprocessingDocument.Open(ms, false);
        _blocks = doc.MainDocumentPart!.Document.Body!.ChildElements
            .Where(e => e is not SectionProperties)
            .Select(e => e.CloneNode(true))
            .ToList();
    }

    private static List<OpenXmlElement> BodyOf(string flatOpc)
    {
        using var ms = new MemoryStream();
        using var doc = WordprocessingDocument.FromFlatOpcString(flatOpc, ms, false);
        return doc.MainDocumentPart!.Document.Body!.ChildElements
            .Where(e => e is not SectionProperties)
            .Select(e => e.CloneNode(true))
            .ToList();
    }
}

internal sealed class FakeWordAutomation : IWordAutomation
{
    public FakeWordDocument? Document { get; set; }
    public bool IsOpen { get; set; } = true;
    public byte[]? FileOnDisk { get; set; }

    public IWordDocument? Attach(string path, bool openIfNeeded)
    {
        if (Document is not null && IsOpen)
            return Document;
        if (!openIfNeeded)
            return null;
        Document = new FakeWordDocument(Path.GetFullPath(path), FileOnDisk ?? File.ReadAllBytes(path));
        IsOpen = true;
        return Document;
    }
}
