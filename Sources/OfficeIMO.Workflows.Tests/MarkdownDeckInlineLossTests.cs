using OfficeIMO.Markdown;
using OfficeIMO.PowerPoint;

namespace OfficeIMO.Workflows.Tests;

public sealed class MarkdownDeckInlineLossTests {
    private const string Target = "https://example.test/runbook";

    [Theory]
    [InlineData("# Title\n\nPlain **Important** [Runbook](https://example.test/runbook)")]
    [InlineData("# Title\n\n- Plain **Important** [Runbook](https://example.test/runbook)")]
    [InlineData("# Title\n\n1. Outer\n   - Plain **Important** [Runbook](https://example.test/runbook)")]
    [InlineData("# Title\n\n> Plain **Important** [Runbook](https://example.test/runbook)")]
    [InlineData("# Plain **Important** [Runbook](https://example.test/runbook)")]
    [InlineData("# Title\n\n## Plain **Important** [Runbook](https://example.test/runbook)")]
    public async Task FlattenedInlineSemanticsAreReportedAndStrictSaveWritesNothing(string markdown) {
        using MarkdownDocument source = MarkdownDocument.Parse(markdown);
        using var output = new MemoryStream();
        var options = new MarkdownPowerPointExportOptions { BlockquotesAsNotes = false };
        OfficeConversionReport report = await source.SaveAsPowerPointAsync(output, options);
        AssertInlineLoss(report);
        output.Position = 0;
        using (PowerPointDocument deck = PowerPointDocument.Load(output)) {
            string visible = string.Join("\n", deck.Slides.SelectMany(slide => slide.TextBoxes).Select(box => box.Text));
            Assert.Contains("Important", visible, StringComparison.Ordinal);
            Assert.Contains("Runbook", visible, StringComparison.Ordinal);
        }

        options.LossPolicy = OfficeLossPolicy.Fail;
        using var rejected = new MemoryStream();
        OfficeConversionException error = await Assert.ThrowsAsync<OfficeConversionException>(() => source.SaveAsPowerPointAsync(rejected, options));
        AssertInlineLoss(error.Report);
        Assert.Equal(0, rejected.Length);
        Assert.True(rejected.CanWrite);
    }

    [Theory]
    [InlineData("Plain ![Image marker](diagram.png)", false)]
    [InlineData("Plain [![Image marker](diagram.png)](https://example.test/runbook)", false)]
    [InlineData("> Plain ![Image marker](diagram.png)", true)]
    public async Task FlattenedInlineImagesReportLossBeforeStrictSave(string body, bool notes) {
        using MarkdownDocument source = MarkdownDocument.Parse("# Title\n\n" + body);
        var options = new MarkdownPowerPointExportOptions();
        using var output = new MemoryStream();
        OfficeConversionReport report = await source.SaveAsPowerPointAsync(output, options);
        AssertImageLoss(report, notes);
        output.Position = 0;
        using (PowerPointDocument deck = PowerPointDocument.Load(output)) {
            Assert.All(deck.Slides, slide => Assert.Empty(slide.Images));
            string retained = string.Join("\n", deck.Slides.SelectMany(slide => slide.TextBoxes).Select(box => box.Text))
                + string.Join("\n", deck.Slides.Select(slide => slide.Notes.Text));
            Assert.Contains("Image marker", retained, StringComparison.Ordinal);
        }

        options.LossPolicy = OfficeLossPolicy.Fail;
        using var rejected = new MemoryStream();
        OfficeConversionException error = await Assert.ThrowsAsync<OfficeConversionException>(() => source.SaveAsPowerPointAsync(rejected, options));
        AssertImageLoss(error.Report, notes);
        Assert.Equal(0, rejected.Length);
    }

    private static void AssertImageLoss(OfficeConversionReport report, bool notes) {
        Assert.True(report.HasLoss);
        Assert.Contains(report.Diagnostics, finding => finding.Code == OfficeDiagnosticCodes.SimplifiedBlock
            && finding.Location == "diagram.png" && finding.Message.Contains("image", StringComparison.OrdinalIgnoreCase)
            && finding.LossKind == (notes ? OfficeConversionLossKind.Approximation : OfficeConversionLossKind.Omission));
    }

    [Fact]
    public async Task UniformFormattingUsesNativeBlockStyleWithoutRejectingStrictOutput() {
        using MarkdownDocument source = MarkdownDocument.Parse("# Title\n\n**_Uniform marker_**");
        using var output = new MemoryStream();
        OfficeConversionReport report;
        try {
            var font = new OfficeThemeFont("sans-serif", Array.Empty<string>());
            report = await source.SaveAsPowerPointAsync(output, new MarkdownPowerPointExportOptions {
                LossPolicy = OfficeLossPolicy.Fail,
                Theme = OfficeTheme.Modern.WithFonts(new OfficeThemeFonts(font, font))
            });
        } catch (OfficeConversionException error) {
            throw new InvalidOperationException("Uniform formatting reported loss: " + string.Join("; ", error.Report.Diagnostics
                .Select(finding => $"{finding.Code} ({finding.LossKind}): {finding.Message}")), error);
        }
        Assert.False(report.HasLoss);
        output.Position = 0;
        using PowerPointDocument deck = PowerPointDocument.Load(output);
        var runs = deck.Slides.SelectMany(slide => slide.TextBoxes).SelectMany(box => box.Paragraphs)
            .SelectMany(paragraph => paragraph.Runs).Where(run => run.Text.Contains("Uniform marker", StringComparison.Ordinal)).ToArray();
        Assert.NotEmpty(runs);
        Assert.All(runs, run => { Assert.True(run.Bold); Assert.True(run.Italic); });
    }

    [Fact]
    public async Task NotesRetainMarkdownTargetsButReportNoninteractiveFormatting() {
        using MarkdownDocument source = MarkdownDocument.Parse("# Title\n\n> Plain **Important** [Runbook](https://example.test/runbook)");
        var converted = await source.ToPowerPointAsync();
        using PowerPointDocument deck = converted.Value;
        Assert.True(converted.Report.HasLoss);
        Assert.Contains(converted.Report.Diagnostics, finding => finding.Code == OfficeDiagnosticCodes.SimplifiedBlock
            && finding.LossKind == OfficeConversionLossKind.Approximation && finding.Message.Contains(Target, StringComparison.Ordinal));
        Assert.DoesNotContain(converted.Report.Diagnostics, finding => finding.Code == OfficeDiagnosticCodes.ShapeHyperlinkOmitted);
        Assert.Contains(deck.Slides, slide => slide.Notes.Text.Contains(Target, StringComparison.Ordinal));
        using var output = new MemoryStream();
        await Assert.ThrowsAsync<OfficeConversionException>(() => source.SaveAsPowerPointAsync(output, new MarkdownPowerPointExportOptions { LossPolicy = OfficeLossPolicy.Fail }));
        Assert.Equal(0, output.Length);
    }

    private static void AssertInlineLoss(OfficeConversionReport report) {
        Assert.True(report.HasLoss);
        Assert.Contains(report.Diagnostics, finding => finding.Code == OfficeDiagnosticCodes.SimplifiedBlock
            && finding.LossKind == OfficeConversionLossKind.Approximation && finding.Message.Contains("bold", StringComparison.OrdinalIgnoreCase));
        Assert.Contains(report.Diagnostics, finding => finding.Code == OfficeDiagnosticCodes.ShapeHyperlinkOmitted
            && finding.LossKind == OfficeConversionLossKind.Omission && finding.Location == Target);
    }
}
