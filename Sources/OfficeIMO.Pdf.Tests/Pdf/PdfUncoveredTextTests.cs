using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public sealed class PdfUncoveredTextTests {
    // U+0378 is unassigned, so no font on any system covers it.
    private const string Uncovered = "\u0378";

    private static (byte[] Bytes, PdfConversionReport Report) Export(Action<PdfDocument> compose, OfficeLossPolicy policy = OfficeLossPolicy.Report) {
        PdfCreateOptions options = PdfCreateOptions.CreateConversionSnapshot(null);
        var report = new PdfConversionReport();
        options.ReportDiagnosticsTo(report);
        using PdfDocument document = PdfDocument.Create(options);
        compose(document);
        return (document.ToBytes(new PdfSaveOptions { LossPolicy = policy }), report);
    }

    private static string Extract(byte[] pdf) =>
        System.Text.RegularExpressions.Regex.Replace(PdfReadDocument.Open(pdf).ExtractText(), @"\s+", " ");

    public static TheoryData<string, Action<PdfDocument>> Places => new() {
        { "paragraph", pdf => pdf.Content.Paragraph("Before " + Uncovered + " after") },
        { "inside a word", pdf => pdf.Content.Paragraph("Be" + Uncovered + "fore") },
        { "heading", pdf => pdf.H1("Head " + Uncovered + " line") },
        { "list", pdf => pdf.Content.NumberedList(new[] { "Item " + Uncovered + " text" }) },
        { "table", pdf => pdf.Content.Table(new[] { new[] { "Cell " + Uncovered + " text", "Other" } }) },
        { "right to left", pdf => pdf.Content.Paragraph("\u05D0\u05D1 " + Uncovered + " \u05D2\u05D3") },
        { "footer", pdf => { pdf.Content.Paragraph("Body"); pdf.Footer(footer => footer.Text("Foot " + Uncovered + " text")); } },
        { "drawing", pdf => {
            var drawing = new OfficeDrawing(200, 40);
            drawing.AddText("Draw " + Uncovered + " text", 0, 0, 200, 40, new OfficeFontInfo("Helvetica", 12));
            pdf.Content.Drawing(drawing);
        } }
    };

    [Theory]
    [MemberData(nameof(Places))]
    public void AnUncoveredCharacterIsMarkedReportedOnceAndStaysInTheText(string place, Action<PdfDocument> compose) {
        (byte[] bytes, PdfConversionReport report) = Export(compose);

        string text = Extract(bytes);
        Assert.Contains(Uncovered, text, StringComparison.Ordinal);
        Assert.DoesNotContain("\u25A1", text, StringComparison.Ordinal);
        PdfConversionWarning finding = Assert.Single(report.Warnings, warning => warning.Message.Contains("U+0378", StringComparison.Ordinal));
        Assert.Equal(OfficeDiagnosticCodes.TextGlyphReplaced, finding.Code);
        Assert.True(report.HasLoss, place);
    }

    [Fact]
    public void ASimplerFormIsPaintedButTheSourceIsExtracted() {
        string source = "fla\u0378g q\u0346 end";
        (byte[] bytes, _) = Export(pdf => pdf.Content.Paragraph(source));

        Assert.Contains(source, Extract(bytes), StringComparison.Ordinal);
    }

    [Fact]
    public void ManyUncoveredCharactersWrapInsideThePage() {
        string source = string.Concat(Enumerable.Repeat(Uncovered, 2000));
        (byte[] bytes, PdfConversionReport report) = Export(pdf => pdf.Content.Paragraph(source));

        using var opened = UglyToad.PdfPig.PdfDocument.Open(bytes);
        Assert.All(opened.GetPages().SelectMany(page => page.Letters.Select(letter => (page.Width, letter))),
            item => Assert.InRange(item.letter.EndBaseLine.X, 0, item.Width));
        Assert.Equal(2000, Extract(bytes).Count(character => character == Uncovered[0]));
        Assert.Single(report.Warnings, warning => warning.Code == OfficeDiagnosticCodes.TextGlyphReplaced);
    }

    [Fact]
    public void FailRefusesTheDocument() =>
        Assert.ThrowsAny<OfficeConversionException>(() => Export(document => document.Content.Paragraph(paragraph => paragraph.AddText("Body \u0378 end")), OfficeLossPolicy.Fail));
}
