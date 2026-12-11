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
/// In-memory stand-in for Word: keeps a body, measures blocks as character spans
/// (text length + 1), and applies InsertXML / Delete on whole blocks.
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
    public List<(WordSpan Span, WordFocus Focus)> Focuses { get; } = [];
    public int OpenUndoRecords { get; private set; }
    public int UndoRecords { get; private set; }
    public bool Saved { get; private set; }

    /// <summary>Simulates Word appending an empty paragraph after a range InsertXML.</summary>
    public bool AddEmptyParagraphOnPartialInsert { get; set; }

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

    public IReadOnlyList<WordSpan> GetBlockSpans(IReadOnlyList<BlockKind> kinds)
    {
        var spans = new List<WordSpan>();
        var pos = 0;
        for (var i = 0; i < kinds.Count; i++)
        {
            if (i >= _blocks.Count)
                throw new WordMirrorDivergedException("fewer blocks");
            if (BodyBlocks.KindOf(_blocks[i]) != kinds[i])
                throw new WordMirrorDivergedException($"kind mismatch at {i}");
            var len = _blocks[i].InnerText.Length + 1;
            spans.Add(new WordSpan(pos, pos + len));
            pos += len;
        }
        return spans;
    }

    public void ReplaceSpan(WordSpan span, string flatOpc)
    {
        ReplaceSpanCalls++;
        var (first, last) = BlocksIn(span);
        var inserted = BodyOf(flatOpc);
        if (AddEmptyParagraphOnPartialInsert)
            inserted.Add(new Paragraph());
        _blocks.RemoveRange(first, last - first + 1);
        _blocks.InsertRange(first, inserted);
    }

    public void DeleteSpan(WordSpan span)
    {
        DeleteSpanCalls++;
        var (first, last) = BlocksIn(span);
        _blocks.RemoveRange(first, last - first + 1);
    }

    public void SetText(WordSpan span, string text)
    {
        SetTextCalls++;
        var pos = 0;
        foreach (var block in _blocks)
        {
            var end = pos + block.InnerText.Length + 1;
            if (span.Start >= pos && span.End < end)
            {
                var local = span.Start - pos;
                var localEnd = span.End - pos;
                var at = 0;
                foreach (var t in block.Descendants<Text>())
                {
                    var len = t.Text.Length;
                    if (local >= at && localEnd <= at + len)
                    {
                        t.Text = t.Text[..(local - at)] + text + t.Text[(localEnd - at)..];
                        return;
                    }
                    at += len;
                }
                throw new InvalidOperationException("Span crosses runs.");
            }
            pos = end;
        }
        throw new InvalidOperationException($"No block holds [{span.Start},{span.End}).");
    }

    public void ReplaceAll(string flatOpc)
    {
        ReplaceAllCalls++;
        _blocks = BodyOf(flatOpc);
    }

    public void Focus(WordSpan span, WordFocus focus) => Focuses.Add((span, focus));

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

    private (int First, int Last) BlocksIn(WordSpan span)
    {
        int pos = 0, first = -1, last = -1;
        for (var i = 0; i < _blocks.Count; i++)
        {
            var end = pos + _blocks[i].InnerText.Length + 1;
            if (pos >= span.Start && end <= span.End)
            {
                if (first < 0) first = i;
                last = i;
            }
            pos = end;
        }
        if (first < 0)
            throw new InvalidOperationException($"No whole block in span [{span.Start},{span.End}).");
        return (first, last);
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
