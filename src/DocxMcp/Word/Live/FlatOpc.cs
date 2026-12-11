using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;

namespace DocxMcp.Word.Live;

/// <summary>Conversions between .docx bytes and the Flat OPC XML that Word's InsertXML / WordOpenXML speak.</summary>
public static class FlatOpc
{
    /// <summary>Whole document as Flat OPC.</summary>
    public static string FromDocx(byte[] docx)
    {
        using var ms = new MemoryStream(docx, writable: false);
        using var doc = WordprocessingDocument.Open(ms, false);
        return doc.ToFlatOpcString();
    }

    /// <summary>
    /// Flat OPC package whose body holds only the top-level blocks
    /// [<paramref name="start"/>, <paramref name="end"/>) of <paramref name="docx"/>.
    /// Styles, numbering, comments, images... are kept so the fragment renders the
    /// same once inserted. The final section properties are dropped: inserting them
    /// would add a section break.
    /// </summary>
    public static string FragmentFromDocx(byte[] docx, int start, int end)
    {
        using var ms = new MemoryStream();
        ms.Write(docx);
        ms.Position = 0;
        using (var doc = WordprocessingDocument.Open(ms, true))
        {
            var body = doc.MainDocumentPart?.Document?.Body
                ?? throw new InvalidOperationException("Document has no body.");
            var index = 0;
            foreach (var child in body.ChildElements.ToList())
            {
                if (child is SectionProperties)
                {
                    child.Remove();
                    continue;
                }
                if (index < start || index >= end)
                    child.Remove();
                index++;
            }
            doc.MainDocumentPart!.Document.Save();
            return doc.ToFlatOpcString();
        }
    }

    /// <summary>Flat OPC (as returned by Document.WordOpenXML) to .docx bytes.</summary>
    public static byte[] ToDocx(string flatOpc)
    {
        using var ms = new MemoryStream();
        using (WordprocessingDocument.FromFlatOpcString(flatOpc, ms, true))
        {
        }
        return ms.ToArray();
    }
}
