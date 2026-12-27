using System.Text;
using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public class PdfMathematicalTextTests {
    [Fact]
    public void ThinSpacesBetweenTheSymbolsOfAFormulaAreKept() {
        PdfDocument document = PdfDocument.Load(CreateFormula());

        // Each symbol is a run of its own, a sixth of an em after the previous one.
        const string formula = "\U0001D44E + \U0001D44F = \U0001D450 \U0001D451";
        Assert.Equal(formula, Assert.Single(Assert.Single(document.Read().Pages).TextBlocks).Text);
        Assert.Equal(formula, document.ExtractText().Trim());
    }

    private static byte[] CreateFormula() {
        var content = new StringBuilder("BT /F1 12 Tf\n");
        double x = 72D;
        foreach (char symbol in "a+b=cd") {
            content.Append(FormattableString.Invariant($"1 0 0 1 {x:0.##} 700 Tm ({symbol}) Tj\n"));
            x += 6D + 2D;
        }
        content.Append("ET");
        const string unicode = "/CIDInit /ProcSet findresource begin 12 dict begin begincmap /CMapName /Math def /CMapType 2 def\n" +
            "1 begincodespacerange <00> <FF> endcodespacerange\n" +
            "3 beginbfchar <2B> <002B> <3D> <003D> <61> <D835DC4E> endbfchar\n" +
            "3 beginbfchar <62> <D835DC4F> <63> <D835DC50> <64> <D835DC51> endbfchar\n" +
            "endcmap end end";
        string widths = string.Join(" ", Enumerable.Repeat("500", 95));
        return Encoding.ASCII.GetBytes(string.Join("\n", new[] {
            "%PDF-1.4",
            "1 0 obj", "<< /Type /Catalog /Pages 2 0 R >>", "endobj",
            "2 0 obj", "<< /Type /Pages /Count 1 /Kids [3 0 R] >>", "endobj",
            "3 0 obj", "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Resources << /Font << /F1 5 0 R >> >> /Contents 4 0 R >>", "endobj",
            "4 0 obj", $"<< /Length {content.Length} >>", "stream", content.ToString(), "endstream", "endobj",
            "5 0 obj", $"<< /Type /Font /Subtype /Type1 /BaseFont /Math /FirstChar 32 /LastChar 126 /Widths [{widths}] /ToUnicode 6 0 R >>", "endobj",
            "6 0 obj", $"<< /Length {unicode.Length} >>", "stream", unicode, "endstream", "endobj",
            "trailer", "<< /Root 1 0 R /Size 7 >>", "%%EOF"
        }));
    }
}
