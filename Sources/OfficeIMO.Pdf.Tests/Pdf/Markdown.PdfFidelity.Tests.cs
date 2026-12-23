using OfficeIMO.Markdown;
using OfficeIMO.Markdown.Pdf;
using OfficeIMO.Pdf;
using OfficeIMO.Drawing;
using OfficeIMO.Rtf;
using OfficeIMO.Rtf.Pdf;
using Xunit;
using PdfPig = UglyToad.PdfPig.PdfDocument;

namespace OfficeIMO.Tests.Pdf;

public sealed class MarkdownPdfFidelityTests {
    [Theory]
    [InlineData("日本語のテキスト。 中文文本。")]
    [InlineData("العربية עברית")]
    public void DefaultExportUsesMultilingualFallbacksAndPreservesCoveredLogicalText(string text) {
        Assert.True((new MarkdownPdfExportOptions().PdfOptions.TextFallbacks & PdfTextFallbackFeatures.MultilingualFonts) != 0);
        // Installed candidates establish available scalar coverage. Complete shaping
        // is verified separately with a pinned font rather than inferred from coverage.
        var fallback = new PdfCreateOptions().TextFallbacks().EmbeddedFontFallbacks;
        if (fallback == null || !fallback.PlanText(text).IsFullyCovered) return;
        var conversion = MarkdownDocument.Parse(text).ConvertToPdfWithEvidence();
        byte[] bytes = conversion.ToBytes();
        Assert.NotEmpty(bytes);
        Assert.Contains(text, PdfReadDocument.Open(bytes).ExtractText());
    }

    [Fact]
    public void DefaultExportUsesAnInstalledFontThatCanFormDevanagariSyllables() {
        // Only these installed families have the layout tables; elsewhere the reported loss is correct.
        if (!new[] { "Nirmala UI", "Devanagari Sangam MN", "Noto Sans Devanagari", "Lohit Devanagari" }.Any(family =>
                new OfficeFontFaceCollection().TryAddInstalledFamily(family, OfficeFontFaceDescriptor.Regular, 64 * 1024 * 1024,
                    CancellationToken.None, out _, out _, 64 * 1024 * 1024))) return;
        const string text = "हिन्दी पुस्तक";

        // The default options throw when text loses its shaping.
        byte[] bytes = MarkdownDocument.Parse(text).ToPdf().ToBytes();

        Assert.Contains(text, PdfReadDocument.Open(bytes).ExtractText(), StringComparison.Ordinal);
    }

    [Fact]
    public void ExplicitNotoArabicFontPreservesLogicalTextWithoutUnsupportedShapingWarnings() {
        const string text = "مرحبا بالعالم";
        byte[] font = File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Typography", "NotoSansArabic-Regular.ttf"));
        var options = new MarkdownPdfExportOptions {
            PdfOptions = new PdfCreateOptions().EmbedStandardFont(PdfStandardFont.Helvetica, font, "Noto Arabic")
        };
        options.PdfOptions.TextFallbacks = PdfTextFallbackFeatures.None;
        options.PdfOptions.ResourcePolicy = PdfResourcePolicy.CreatePortableDeterministic();

        PdfDocumentConversionResult conversion = MarkdownDocument.Parse(text).ConvertToPdfWithEvidence(options);
        byte[] bytes = conversion.ToBytes();

        Assert.Equal(text, PdfReadDocument.Open(bytes).ExtractText().Trim());
        Assert.DoesNotContain(conversion.Warnings, warning => warning.Code is
            "unsupported-bidirectional-text-layout" or "unsupported-complex-script-shaping");
        conversion.ThrowIfLoss();
    }

    [Fact]
    public void RtfDefaultExportUsesSharedMultilingualFallbacks() {
        var options = new RtfPdfExportOptions();
        Assert.True((options.Clone().PdfOptions.TextFallbacks & PdfTextFallbackFeatures.MultilingualFonts) != 0);
        const string text = "日本語のテキスト。 中文文本。";
        var fallback = new PdfCreateOptions().TextFallbacks().EmbeddedFontFallbacks;
        if (fallback == null || !fallback.PlanText(text).IsFullyCovered) return;
        var document = RtfDocument.Create();
        document.AddParagraph(text);
        Assert.Contains("中文文本", PdfReadDocument.Open((document.ToPdf()).ToBytes()).ExtractText());
    }

    [Fact]
    public void CodeBlocksKeepLeadingSpacesTabsAndRepeatedWhitespaceWithoutChangingProse() {
        var document = MarkdownDocument.Parse("```text\nROOT\n    SPACE  GAP\n\tTAB\n\t\tDEEP\n```\n\nProse   normal.");
        using var pdf = PdfPig.Open((document.ToPdf(new MarkdownPdfExportOptions { PdfOptions = { TextFallbacks = PdfTextFallbackFeatures.None } })).ToBytes());
        var letters = pdf.GetPage(1).Letters;
        var root = letters.First(l => l.Value == "R");
        var space = letters.First(l => l.Value == "S");
        var tab = letters.First(l => l.Value == "T" && l.StartBaseLine.Y < root.StartBaseLine.Y);
        var deep = letters.First(l => l.Value == "D");
        Assert.True(space.StartBaseLine.X > root.StartBaseLine.X + 15D);
        Assert.True(tab.StartBaseLine.X > root.StartBaseLine.X + 20D);
        Assert.True(deep.StartBaseLine.X > tab.StartBaseLine.X + 20D);
        Assert.Contains("Courier", space.FontName);
        var codeLine = letters.Where(l => l.StartBaseLine.Y == space.StartBaseLine.Y && !string.IsNullOrWhiteSpace(l.Value)).ToArray();
        var e = codeLine[4];
        var g = codeLine[5];
        Assert.True(g.StartBaseLine.X - e.StartBaseLine.X > e.Width * 2.5D);
    }

    [Theory]
    [InlineData("Body `WiMi` end.")]
    [InlineData("| H |\n| --- |\n| `WiMi` |")]
    public void InlineCodeUsesTheCodeBlockMonospaceFamily(string source) {
        using var pdf = PdfPig.Open((MarkdownDocument.Parse(source).ToPdf(new MarkdownPdfExportOptions { PdfOptions = { TextFallbacks = PdfTextFallbackFeatures.None } })).ToBytes());
        var code = pdf.GetPage(1).Letters.Where(l => "WiMi".Contains(l.Value) && l.Value.Length == 1).ToArray();
        Assert.Equal(4, code.Length);
        Assert.All(code, letter => Assert.Contains("Courier", letter.FontName));
        Assert.Equal(code[0].Width, code[1].Width, 3);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void FootnoteReferenceIsSuperscriptWithDestinationAndDefinitionFollowsBody(bool table) {
        string lead = table ? "| Header |\n| --- |\n| Body[^1]. |" : "Body[^1].";
        var result = MarkdownDocument.Parse(lead + "\n\n[^1]: Data source: dashboard.\n\nTail.").ConvertToPdfWithEvidence();
        byte[] bytes = result.ToBytes();
        using var pdf = PdfPig.Open(bytes);
        var letters = pdf.GetPage(1).Letters;
        var marker = letters.First(l => l.Value == "1");
        var body = letters.First(l => l.Value == "B");
        Assert.True(marker.StartBaseLine.Y > body.StartBaseLine.Y);
        Assert.True(marker.FontSize < body.FontSize);
        string text = PdfReadDocument.Open(bytes).ExtractText();
        Assert.True(text.IndexOf("Tail.", StringComparison.Ordinal) < text.IndexOf("Data source:", StringComparison.Ordinal));
        Assert.DoesNotContain(result.Warnings, w => w.Code == "UnresolvedInternalLink");
        Assert.Contains("fn:1", System.Text.Encoding.ASCII.GetString(bytes));
        Assert.Contains("/GoTo", System.Text.Encoding.ASCII.GetString(bytes));
    }

    [Theory]
    [InlineData(OfficeImageExportFormat.Png)]
    [InlineData(OfficeImageExportFormat.Jpeg)]
    [InlineData(OfficeImageExportFormat.Svg)]
    public void MarkdownPageImagesUseSerializedPdfPaginationAndGeometry(OfficeImageExportFormat format) {
        var conversion = MarkdownDocument.Parse("# First\n\n```text\n    Indented\n```\n\n" + string.Join("\n\n", Enumerable.Repeat("A paragraph with `code` and a note[^1].", 30)) + "\n\n[^1]: Data source: dashboard.")
            .ConvertToPdfWithEvidence(new MarkdownPdfExportOptions { PdfOptions = new PdfCreateOptions { PageSetup = {
                Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(300), global::OfficeIMO.OfficeLength.Points(300)),
                Margins = { Left = global::OfficeIMO.OfficeLength.Points(20), Right = global::OfficeIMO.OfficeLength.Points(20), Top = global::OfficeIMO.OfficeLength.Points(20), Bottom = global::OfficeIMO.OfficeLength.Points(20) }
            } } });
        var options = new PdfImageExportOptions { Scale = 0.75D, Format = format };
        var direct = conversion.CreateImageExportOperation(options).Export();
        var reopened = PdfReadDocument.Open(conversion.ToBytes());
        var saved = reopened.CreateImageExportOperation(options).Export();
        Assert.True(direct.Count > 1);
        Assert.Equal(reopened.Pages.Count, direct.Count);
        for (int i = 0; i < direct.Count; i++) {
            Assert.Equal(saved[i].Width, direct[i].Width);
            Assert.Equal(saved[i].Height, direct[i].Height);
            Assert.Equal(saved[i].Bytes, direct[i].Bytes);
        }
    }
}
