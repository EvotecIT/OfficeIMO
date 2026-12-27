using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

/// <summary>How a field's text is drawn when the file has no drawing of it, for display, filling and appended updates alike.</summary>
public class PdfFormFieldAppearanceLayoutTests {
    // The digits 0 to 2 and the bullet have glyphs, each with a width of its own; the other codes have none.
    private static readonly string Font = "<< /Type /Font /Subtype /Type1 /BaseFont /Custom /FirstChar 48 /LastChar 128 /Widths [400 400 400" +
        string.Concat(Enumerable.Repeat(" 0", 77)) + " 700] /FontDescriptor << /Type /FontDescriptor /FontName /Custom /Flags 32 >> /Encoding << /Type /Encoding /Differences [128 /bullet] >> >>";

    private static readonly string[] AllPaths = { "display", "fill", "append" };

    public static TheoryData<string> Paths => new(AllPaths);

    [Theory]
    [MemberData(nameof(Paths))]
    public void TextTakesItsCodesAndWidthsFromTheFontOfTheForm(string path) {
        string content = Draw(path, "\u202201", "/Q 2 /DA (/Form 10 Tf 0 g)");

        // 15 points of text end three points before the right edge of a 100 point field.
        Assert.Contains("/Form 10 Tf", content, StringComparison.Ordinal);
        Assert.Contains("<803031> Tj", content, StringComparison.Ordinal);
        Assert.Equal(82D, TextStart(content), 2);
    }

    [Theory]
    [MemberData(nameof(Paths))]
    public void TextTheFontCannotWriteAndNamesOfStandardFontsUseAStandardFont(string path) {
        // A field's own font list adds to the form's.
        Assert.Contains("/Form 10 Tf", Draw(path, "0", "/DR << /Font << /Other << /Type /Font /Subtype /Type1 /BaseFont /Helvetica >> >> >> /DA (/Form 10 Tf 0 g)"), StringComparison.Ordinal);
        // The form's font has no glyph for a letter.
        Assert.Contains("/Helv 10 Tf", Draw(path, "A", "/DA (/Form 10 Tf 0 g)"), StringComparison.Ordinal);
        // No resource lists this font, so its name decides the widths: five glyphs of 600 units.
        string content = Draw(path, "iiiii", "/Q 2 /DA (/CourierNew 10 Tf 0 g)");
        Assert.Contains("/CourierNew 10 Tf", content, StringComparison.Ordinal);
        Assert.Equal(67D, TextStart(content), 2);
    }

    [Theory]
    [InlineData("0", 100, 40, "", 29.6)]                // fills the height
    [InlineData("0000000000", 46, 40, "", 10)]          // shrinks to the width
    [InlineData("000", 60, 40, "/Ff 16777216 /MaxLen 10", 15)] // shrinks to a comb cell
    [InlineData("0\n0", 100, 40, "/Ff 4096", 12)]        // wrapped text starts at 12 points
    [InlineData("00000\n00000\n00000", 100, 34, "/Ff 4096", 9)]
    public void AutomaticSizeFitsTheField(string value, double width, double height, string entries, double expected) {
        foreach (string path in AllPaths) {
            string content = Draw(path, value, "/DA (/Form 0 Tf 0 g) " + entries, width, height);
            Assert.Equal(expected, double.Parse(Regex.Match(content, @"/Form ([\d.]+) Tf").Groups[1].Value, CultureInfo.InvariantCulture), 2);
        }
    }

    [Fact]
    public void WrappedTextKeepsTheLineThatPartlyFits() {
        // Baselines at 22.5, 10.5, -1.5 and -13.5 points: the box still shows most of the third line and none of the fourth.
        foreach (string path in AllPaths) {
            Assert.Equal(3, Regex.Matches(Draw(path, "0\n0\n0\n0", "/Ff 4096 /DA (/Form 10 Tf 0 g)", 100D, 34D), " Tj").Count);
        }
    }

    [Theory]
    [InlineData(0, 3)]
    [InlineData(1, 43)]
    [InlineData(2, 93)]
    public void CombCellsFollowTheAlignmentOfTheField(int alignment, double expected) {
        // One 4 point glyph in cells of 10 points: the first, fifth or last cell.
        string entries = "/Ff 16777216 /MaxLen 10 /DA (/Form 10 Tf 0 g) /Q " + alignment;
        foreach (string path in AllPaths) {
            Assert.Equal(expected, TextStart(Draw(path, "0", entries)), 2);
        }
    }

    [Theory]
    [MemberData(nameof(Paths))]
    public void AFieldHasOnlyTheBackgroundAndBorderItDeclares(string path) {
        Assert.DoesNotMatch(@"\bre\b", Draw(path, "0", "/DA (/Form 10 Tf 0 g)"));
        string content = Draw(path, "0", "/DA (/Form 10 Tf 0 g) /MK << /BG [0.5] /BC [0 1 1 0] >>");
        Assert.Matches(@"0\.50?\d? 0\.50?\d? 0\.50?\d? rg 0 0 100 20 re f", content);
        Assert.Contains("1 0 0 RG", content, StringComparison.Ordinal);
    }

    private static double TextStart(string content) =>
        double.Parse(Regex.Match(content, @"(-?[\d.]+) [\d.]+ Td").Groups[1].Value, CultureInfo.InvariantCulture);

    private static string Draw(string path, string value, string entries, double width = 100D, double height = 20D) {
        if (path == "display") {
            Dictionary<int, PdfIndirectObject> shown = Read(Build(value, entries, width, height));
            Assert.True(PdfFormFiller.TryCreateTransientWidgetAppearance(shown, Widget(shown),
                (PdfDictionary)shown[5].Value, out PdfStream drawn));
            return PdfEncoding.Latin1GetString(drawn.Data);
        }

        byte[] source = Build(string.Empty, entries, width, height);
        var values = new Dictionary<string, string> { ["Name"] = value };
        Dictionary<int, PdfIndirectObject> objects = Read(path == "fill"
            ? PdfFormFiller.FillFields(source, values)
            : PdfIncrementalUpdater.UpdateFormFields(source, values, new PdfIncrementalFormFieldUpdateOptions { GenerateAppearanceStreams = true }));
        var appearance = (PdfDictionary)Widget(objects).Items["AP"];
        var stream = (PdfStream)objects[((PdfReference)appearance.Items["N"]).ObjectNumber].Value;
        return PdfEncoding.Latin1GetString(OfficeIMO.Pdf.Filters.StreamDecoder.Decode(stream, objects));
    }

    private static Dictionary<int, PdfIndirectObject> Read(byte[] pdf) => PdfSyntax.ParseObjects(pdf).Map;

    private static PdfDictionary Widget(Dictionary<int, PdfIndirectObject> objects) => objects.Values.Select(static item => item.Value)
        .OfType<PdfDictionary>().Last(static item => item.Get<PdfName>("Subtype")?.Name == "Widget");

    private static byte[] Build(string value, string entries, double width, double height) {
        string hex = string.Concat(Encoding.BigEndianUnicode.GetBytes(value).Select(static item => item.ToString("X2", CultureInfo.InvariantCulture)));
        string[] objects = {
            "<< /Type /Catalog /Pages 2 0 R /AcroForm 5 0 R >>",
            "<< /Type /Pages /Count 1 /Kids [3 0 R] >>",
            "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 300 300] /Resources << >> /Annots [4 0 R] >>",
            FormattableString.Invariant($"<< /Type /Annot /Subtype /Widget /P 3 0 R /FT /Tx /T (Name) /V <FEFF{hex}> /Rect [10 10 {10 + width} {10 + height}] {entries} >>"),
            "<< /Fields [4 0 R] /DR << /Font << /Form 6 0 R >> >> >>",
            Font
        };
        var pdf = new StringBuilder("%PDF-1.7\n");
        var offsets = new int[objects.Length];
        for (int index = 0; index < objects.Length; index++) {
            offsets[index] = pdf.Length;
            pdf.Append(index + 1).Append(" 0 obj\n").Append(objects[index]).Append("\nendobj\n");
        }
        int xref = pdf.Length;
        pdf.Append("xref\n0 ").Append(objects.Length + 1).Append("\n0000000000 65535 f \n");
        foreach (int offset in offsets) pdf.Append(offset.ToString("D10", CultureInfo.InvariantCulture)).Append(" 00000 n \n");
        pdf.Append("trailer\n<< /Size ").Append(objects.Length + 1).Append(" /Root 1 0 R >>\nstartxref\n").Append(xref).Append("\n%%EOF\n");
        return Encoding.ASCII.GetBytes(pdf.ToString());
    }
}
