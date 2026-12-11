using System.Security.Cryptography;
using System.Text;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using DocxMcp.Helpers;

namespace DocxMcp.Word.Live;

/// <summary>One top-level block of the document body.</summary>
public sealed record BodyBlock(BlockKind Kind, string Fingerprint, string Text);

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
            blocks.Add(new BodyBlock(KindOf(child), Fingerprint(child), Normalize(child.InnerText)));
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
