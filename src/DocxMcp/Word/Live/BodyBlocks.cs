using System.Security.Cryptography;
using System.Text;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using DocxMcp.Helpers;

namespace DocxMcp.Word.Live;

/// <summary>One top-level block of the document body.</summary>
/// <param name="Shape">Hash of the block with every text emptied: equal shapes mean
/// only the text changed.</param>
/// <param name="RunTexts">Text of each run, for a "simple" paragraph (only runs of
/// plain text, where Word's character positions match the text); null otherwise.</param>
public sealed record BodyBlock(BlockKind Kind, string Fingerprint, string Text,
    string Shape = "", IReadOnlyList<string>? RunTexts = null);

/// <summary>Top-level body blocks of a document, used to find what changed between two states.</summary>
public static class BodyBlocks
{
    /// <summary>Blocks of a .docx (body children, final section properties excluded).</summary>
    public static IReadOnlyList<BodyBlock> FromBytes(byte[] docx)
    {
        using var ms = new MemoryStream(docx, writable: false);
        using var doc = WordprocessingDocument.Open(ms, false);
        return FromDocument(doc);
    }

    public static IReadOnlyList<BodyBlock> FromDocument(WordprocessingDocument doc)
    {
        var body = doc.MainDocumentPart?.Document?.Body;
        if (body is null)
            return [];

        var blocks = new List<BodyBlock>();
        foreach (var child in body.ChildElements)
        {
            if (child is SectionProperties)
                continue;
            blocks.Add(new BodyBlock(KindOf(child), Fingerprint(child), Normalize(child.InnerText),
                Shape(child), SimpleRunTexts(child)));
        }
        return blocks;
    }

    public static BlockKind KindOf(OpenXmlElement element) => element switch
    {
        Paragraph => BlockKind.Paragraph,
        Table => BlockKind.Table,
        _ => BlockKind.Other,
    };

    /// <summary>Hash of the block XML without volatile ID / revision-session attributes.</summary>
    private static string Fingerprint(OpenXmlElement element)
    {
        var clone = element.CloneNode(true);
        ContentHasher.StripIdAttributes(clone);
        foreach (var d in clone.Descendants())
            ContentHasher.StripIdAttributes(d);
        var hash = SHA256.HashData(Encoding.UTF8.GetBytes(clone.OuterXml));
        return Convert.ToHexString(hash, 0, 12);
    }

    private static string Shape(OpenXmlElement element)
    {
        var clone = element.CloneNode(true);
        foreach (var t in clone.Descendants<Text>())
            t.Text = string.Empty;
        return Fingerprint(clone);
    }

    /// <summary>Run texts of a paragraph made only of plain-text runs, else null.</summary>
    public static IReadOnlyList<string>? SimpleRunTexts(OpenXmlElement element)
    {
        if (element is not Paragraph p)
            return null;
        var texts = new List<string>();
        foreach (var child in p.ChildElements)
        {
            switch (child)
            {
                case ParagraphProperties:
                    continue;
                case Run run:
                    var sb = new StringBuilder();
                    foreach (var rc in run.ChildElements)
                    {
                        if (rc is RunProperties) continue;
                        if (rc is Text t) { sb.Append(t.Text); continue; }
                        return null; // tab, break, field, drawing...: positions differ in Word
                    }
                    texts.Add(sb.ToString());
                    break;
                default:
                    return null; // hyperlink, bookmark, field, revision...
            }
        }
        return texts;
    }

    /// <summary>
    /// When only the text of one run changed between two simple paragraphs of the same
    /// shape, the character range to replace (relative to the paragraph start) and the
    /// new text. Null otherwise.
    /// </summary>
    public static (int Start, int End, string Text)? TextEdit(
        IReadOnlyList<string> before, IReadOnlyList<string> after)
    {
        if (before.Count != after.Count)
            return null;
        var changed = -1;
        for (var i = 0; i < before.Count; i++)
        {
            if (before[i] == after[i]) continue;
            if (changed >= 0) return null; // more than one run changed
            changed = i;
        }
        if (changed < 0)
            return null;

        var offset = 0;
        for (var i = 0; i < changed; i++)
            offset += before[i].Length;

        var oldText = before[changed];
        var newText = after[changed];
        var prefix = 0;
        while (prefix < oldText.Length && prefix < newText.Length && oldText[prefix] == newText[prefix])
            prefix++;
        var suffix = 0;
        while (suffix < oldText.Length - prefix && suffix < newText.Length - prefix
               && oldText[oldText.Length - 1 - suffix] == newText[newText.Length - 1 - suffix])
            suffix++;

        return (offset + prefix, offset + oldText.Length - suffix,
            newText.Substring(prefix, newText.Length - prefix - suffix));
    }

    private static string Normalize(string text) => text.Replace(' ', ' ').Trim();

    /// <summary>
    /// Smallest window that differs between <paramref name="before"/> and
    /// <paramref name="after"/> (common prefix and suffix trimmed). Returns null when
    /// both are identical. The window is [Start, BeforeEnd) in the old state and
    /// [Start, AfterEnd) in the new one; either side may be empty.
    /// </summary>
    public static ChangeWindow? Diff(IReadOnlyList<string> before, IReadOnlyList<string> after)
    {
        var prefix = 0;
        var max = Math.Min(before.Count, after.Count);
        while (prefix < max && before[prefix] == after[prefix])
            prefix++;

        if (prefix == before.Count && prefix == after.Count)
            return null;

        var suffix = 0;
        while (suffix < max - prefix
               && before[before.Count - 1 - suffix] == after[after.Count - 1 - suffix])
            suffix++;

        return new ChangeWindow(prefix, before.Count - suffix, after.Count - suffix);
    }
}

/// <summary>Changed blocks: [Start, BeforeEnd) replaced by [Start, AfterEnd).</summary>
public readonly record struct ChangeWindow(int Start, int BeforeEnd, int AfterEnd)
{
    public bool BeforeEmpty => BeforeEnd == Start;
    public bool AfterEmpty => AfterEnd == Start;

    /// <summary>
    /// Widen an empty side by one unchanged neighbour so the Word range to replace
    /// is never empty: pure insertions and deletions then become replacements, which
    /// also never delete the document's final paragraph mark.
    /// </summary>
    public ChangeWindow Widen(int beforeCount)
    {
        if (!BeforeEmpty && !AfterEmpty)
            return this;
        // Prefer the following block (keeps the insertion point's own formatting);
        // fall back to the previous one at the end of the document.
        if (BeforeEnd < beforeCount)
            return new ChangeWindow(Start, BeforeEnd + 1, AfterEnd + 1);
        if (Start > 0)
            return new ChangeWindow(Start - 1, BeforeEnd, AfterEnd);
        return this;
    }
}
