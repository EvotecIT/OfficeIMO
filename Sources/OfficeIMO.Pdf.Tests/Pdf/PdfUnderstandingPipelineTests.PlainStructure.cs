using System.Linq;
using System.Text;
using OfficeIMO.Pdf;
using OfficeIMO.Html.Pdf;
using OfficeIMO.Pdf.Word;
using OfficeIMO.Reader.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

/// <summary>The structure of files without tags, read from where their text stands and how it looks.</summary>
public partial class PdfUnderstandingPipelineTests {
    [Theory]
    [InlineData("All information is free", "This list has more informa-", "tion for the reader", "This list has more information for the reader")]
    [InlineData("One well-known place", "It became a well-", "known place for all", "It became a well-known place for all")]
    [InlineData("The pre- and postwar years", "These houses are pre-", "and postwar buildings", "These houses are pre- and postwar buildings")]
    [InlineData("Office hours", "Look at officeimo.com/pdf-", "reader for the rest", "Look at officeimo.com/pdf- reader for the rest")]
    public void HyphenAtTheEndOfALineIsReadAsTheDocumentWritesTheWord(string elsewhere, string line, string next, string expected) {
        PdfDocumentReadResult result = ReadPlain(Text(72, 700, 14, elsewhere) + Text(72, 640, 14, line, next));

        Assert.Equal(expected, Assert.Single(result.Pages).Paragraphs.Last().Text);
        Assert.Contains(expected, result.ToHtml());
        using OfficeIMO.Word.WordDocument word = result.ConvertToWordWithEvidence().Value;
        Assert.Contains(expected, ReadWordBody(word));
    }

    private static string Text(int x, int y, int pitch, params string[] lines) => Text("F1", 12, x, y, pitch, lines);

    private static string Text(string font, int size, int x, int y, int pitch, params string[] lines) {
        var content = new StringBuilder("BT /").Append(font).Append(' ').Append(size).Append(" Tf ").Append(x).Append(' ').Append(y).Append(" Td ");
        for (int index = 0; index < lines.Length; index++) {
            if (index > 0) content.Append("0 -").Append(pitch).Append(" Td ");
            content.Append('(').Append(lines[index].Replace("(", "\\(").Replace(")", "\\)")).Append(") Tj ");
        }
        return content.Append("ET\n").ToString();
    }

    /// <summary>Reads untagged pages; F1 is the regular font and F2 the bold one.</summary>
    private static PdfDocumentReadResult ReadPlain(params string[] contents) {
        var objects = new List<string> {
            "<< /Type /Catalog /Pages 2 0 R >>",
            "<< /Type /Pages /Kids [" + string.Join(" ", contents.Select(static (_, index) => 5 + index * 2 + " 0 R")) + "] /Count " + contents.Length + " >>",
            "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>",
            "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica-Bold >>"
        };
        foreach (string content in contents) {
            objects.Add("<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Resources << /Font << /F1 3 0 R /F2 4 0 R >> >> /Contents " + (objects.Count + 2) + " 0 R >>");
            objects.Add("<< /Length " + content.Length + " >>\nstream\n" + content + "endstream");
        }
        return PdfDocument.Load(BuildClassicPdf(objects.ToArray())).Read();
    }
}
