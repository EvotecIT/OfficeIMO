using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public sealed class PdfCanvasTextBoxTruncationTests {
    [Fact]
    public void TruncatedBoxWritesOnlyTheLinesThatFitAndSkipsHiddenParagraphs() {
        // The second paragraph cannot be written with an unembedded standard font, so it fails while it fits the box.
        const string text = "Visible line\nĀā";
        Assert.Throws<PdfTextEncodingPreflightException>(() => Render(text, height: 40));

        using var document = PdfDocument.Load(Render(text, height: 14));
        string extracted = document.ExtractText();
        Assert.Contains("Visible line", extracted);
        Assert.DoesNotContain("Ā", extracted);
    }

    [Fact]
    public void FinalLineWhosePaintFitsTheFrameIsKept() {
        // The accent clearance plus two 12 pt advances exceed 24 pt, but both lines' ink fits inside it.
        using var document = PdfDocument.Load(Render("É\nEnd", height: 24, lineHeight: 12).ToBytes());
        string extracted = document.ExtractText();
        Assert.Contains("É", extracted);
        Assert.Contains("End", extracted);
    }

    [Fact]
    public void FinalLineWhoseGlyphPaintsBelowTheFrameIsDropped() {
        // Courier's bar paints below the font descender: the descent fits the 109 pt frame, but the bar would cross it.
        var run = new PdfTextRun("B\n|", standardFont: PdfStandardFont.Courier);
        using var document = PdfDocument.Load(Render(run, height: 109, fontSize: 50, lineHeight: 60).ToBytes());
        string extracted = document.ExtractText();
        Assert.Contains("B", extracted);
        Assert.DoesNotContain("|", extracted);
    }

    [Fact]
    public void HiddenParagraphSelectionFollowsRunAndFontChangesAfterAnalysis() {
        // Analysis leaves out the hidden paragraph until a smaller run or document font makes it fit.
        var run = new PdfTextRun("Visible line\nĀā", fontSize: OfficeLength.Points(20));
        PdfDocument document = Render(run, height: 16, fontSize: 4);
        Assert.False(ReportsHiddenText(document));
        run.FontSize(OfficeLength.Points(5));
        Assert.True(ReportsHiddenText(document));

        var options = Options();
        options.DefaultFontSize = OfficeLength.Points(20);
        document = Render(new PdfTextRun("Visible line\nĀā"), height: 16, fontSize: null, options);
        Assert.False(ReportsHiddenText(document));
        document.Compose(compose => compose.Settings(settings => settings.DefaultFontSize = OfficeLength.Points(5)));
        Assert.True(ReportsHiddenText(document));

        static bool ReportsHiddenText(PdfDocument document) =>
            document.AnalyzeTextEncoding().Any(diagnostic => diagnostic.Text.Contains('Ā'));
    }

    private static PdfCreateOptions Options() => new() {
        BackgroundColor = null,
        EmbedDefaultFonts = false,
        PageSetup = { Size = new OfficePageSize(OfficeLength.Points(400), OfficeLength.Points(300)) }
    };

    private static byte[] Render(string text, double height) => Render(new PdfTextRun(text), height).ToBytes();

    private static PdfDocument Render(string text, double height, double lineHeight) =>
        Render(new PdfTextRun(text), height, lineHeight: lineHeight);

    private static PdfDocument Render(PdfTextRun run, double height, double? fontSize = 10, PdfCreateOptions? options = null,
        double? lineHeight = null) =>
        PdfDocument.Create(options ?? Options()).Canvas(canvas => canvas.TextBox(new[] { run },
            OfficeLength.Points(10), OfficeLength.Points(10), OfficeLength.Points(150), OfficeLength.Points(height),
            new PdfCanvasTextBoxStyle {
                Background = null,
                BorderColor = null,
                PaddingLeft = OfficeLength.Points(0), PaddingRight = OfficeLength.Points(0),
                PaddingTop = OfficeLength.Points(0), PaddingBottom = OfficeLength.Points(0),
                FontSize = fontSize is double size ? OfficeLength.Points(size) : null,
                LineHeight = lineHeight is double leading ? OfficeLength.Points(leading) : null,
                TruncateWrappedLines = true
            }));
}
