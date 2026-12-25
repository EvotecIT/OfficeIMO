using OfficeIMO.Drawing;
using OfficeIMO.Excel;
using OfficeIMO.Markup;
using OfficeIMO.Markup.Excel;
using OfficeIMO.Markup.PowerPoint;
using OfficeIMO.Markup.Word;
using OfficeIMO.PowerPoint;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests.Markup;

public class OfficeMarkupTextFormattingTests {
    [Fact]
    public void SharedConversionResult_PreservesTypedMarkupFailure() {
        var diagnostic = new OfficeMarkupDiagnostic(
            OfficeDiagnosticSeverity.Error,
            "Invalid markup contract.");
        var result = new OfficeMarkupConversionResult<object>(new object(), new[] { diagnostic });

        OfficeMarkupConversionException exception = Assert.Throws<OfficeMarkupConversionException>(
            () => result.RequireValue());

        Assert.Same(diagnostic, Assert.Single(exception.Diagnostics));
    }

    [Fact]
    public void SharedConversionReport_PreservesExplicitOmissionWithoutChangingLegacyWarningDefaults() {
        var omitted = new OfficeMarkupDiagnostic(
            OfficeDiagnosticSeverity.Warning,
            "Source block omitted.",
            node: null,
            lossKind: OfficeConversionLossKind.Omission);
        var legacyWarning = new OfficeMarkupDiagnostic(
            OfficeDiagnosticSeverity.Warning,
            "Source block approximated.");
        var report = new OfficeMarkupConversionReport(new[] { omitted, legacyWarning });

        Assert.Equal(OfficeConversionLossKind.Omission, omitted.LossKind);
        Assert.Equal(OfficeConversionLossKind.Approximation, legacyWarning.LossKind);
        Assert.Equal(
            new[] { OfficeConversionLossKind.Omission, OfficeConversionLossKind.Approximation },
            report.Diagnostics.Select(static diagnostic => diagnostic.LossKind));
        Assert.True(report.HasLoss);
        Assert.ThrowsAny<OfficeMarkupConversionException>(() => report.ThrowIfLoss());
    }

    [Fact]
    public void SharedConversionReport_FailsClosedWhenAnExplicitErrorClaimsNoLoss() {
        var diagnostic = new OfficeMarkupDiagnostic(
            OfficeDiagnosticSeverity.Error,
            "The target could not be produced.",
            node: null,
            lossKind: OfficeConversionLossKind.None);
        var report = new OfficeMarkupConversionReport(new[] { diagnostic });

        Assert.False(report.Succeeded);
        Assert.True(report.HasLoss);
        Assert.Equal(OfficeConversionLossKind.Failure, diagnostic.LossKind);
        Assert.Equal(OfficeConversionLossKind.Failure, Assert.Single(report.Diagnostics).LossKind);
        Assert.ThrowsAny<OfficeMarkupConversionException>(() => report.ThrowIfLoss());
    }

    [Fact]
    public void NativeMarkupAdapters_ClassifyOmittedBlocksAsOmissions() {
        var excelSource = new OfficeMarkupDocument(OfficeMarkupProfile.Workbook);
        excelSource.AddBlock(new OfficeMarkupCodeBlock("text", "omitted"));
        OfficeIMO.OfficeConversionReport conversionReport1 = null!;
        var excel = excelSource.ToExcel(new() { OnReport = r => conversionReport1 = r });
        var excelReport = (OfficeMarkupConversionReport)conversionReport1;

        var powerPointSource = new OfficeMarkupDocument(OfficeMarkupProfile.Presentation);
        powerPointSource.AddBlock(new OfficeMarkupRawMarkdownBlock("omitted"));
        OfficeIMO.OfficeConversionReport conversionReport2 = null!;
        var powerPoint = powerPointSource.ToPowerPoint(new MarkupPowerPointExportOptions { MermaidDiagramsAsImages = false, IncludeUnsupportedBlocksAsText = false, OnReport = r => conversionReport2 = r });
        var powerPointReport = (OfficeMarkupPowerPointConversionReport)conversionReport2;

        var wordSource = new OfficeMarkupDocument(OfficeMarkupProfile.Document);
        wordSource.AddBlock(new OfficeMarkupExtensionBlock("custom", new Dictionary<string, string>(), "omitted"));
        OfficeIMO.OfficeConversionReport conversionReport3 = null!;
        var word = wordSource.ToWord(new MarkupWordExportOptions { IncludeUnsupportedBlocksAsText = false, OnReport = r => conversionReport3 = r });
        var wordReport = (OfficeMarkupConversionReport)conversionReport3;

        using (excel)
        using (powerPoint)
        using (word) {
            Assert.Contains(excelReport.Diagnostics,
                diagnostic => diagnostic.LossKind == OfficeConversionLossKind.Omission);
            Assert.Contains(powerPointReport.Diagnostics,
                diagnostic => diagnostic.LossKind == OfficeConversionLossKind.Omission);
            Assert.Contains(wordReport.Diagnostics,
                diagnostic => diagnostic.LossKind == OfficeConversionLossKind.Omission);
        }
    }

    [Fact]
    public void PowerPointConversion_PreservesTypedMarkupFailure() {
        var source = new OfficeMarkupDocument(OfficeMarkupProfile.Presentation);
        source.AddBlock(new OfficeMarkupSheetBlock("Invalid for presentations"));

        OfficeConversionException exception = Assert.Throws<OfficeConversionException>(() =>
            source.ToPowerPoint(new MarkupPowerPointExportOptions { MermaidDiagramsAsImages = false }));
        OfficeMarkupPowerPointConversionReport report = Assert.IsType<OfficeMarkupPowerPointConversionReport>(exception.Report);
        Assert.Contains(report.NativeDiagnostics, diagnostic =>
            diagnostic.Severity == OfficeDiagnosticSeverity.Error);
    }

    [Fact]
    public void PowerPointThemePreservesHeadingBodyAndExplicitFonts() {
        var slide = new OfficeMarkupSlideBlock("Theme title");
        slide.AddBlock(new OfficeMarkupHeadingBlock(2, "Content heading"));
        var custom = new OfficeMarkupHeadingBlock(2, "Explicit heading");
        custom.SetAttribute("font-family", "Consolas");
        slide.AddBlock(custom);
        slide.AddBlock(new OfficeMarkupParagraphBlock("Body marker"));
        var source = new OfficeMarkupDocument(OfficeMarkupProfile.Presentation);
        source.AddBlock(slide);
        using PowerPointDocument presentation = source.ToPowerPoint(new MarkupPowerPointExportOptions { Theme = OfficeTheme.Boardroom });
        using var saved = new MemoryStream();
        presentation.Save(saved);
        saved.Position = 0;
        using PowerPointDocument reopened = PowerPointDocument.Load(saved);
        var runs = reopened.Slides.SelectMany(item => item.TextBoxes).SelectMany(box => box.Paragraphs).SelectMany(paragraph => paragraph.Runs).ToArray();
        Assert.Equal("Georgia", Assert.Single(runs, run => run.Text == "Content heading").FontFamily);
        Assert.Equal("Consolas", Assert.Single(runs, run => run.Text == "Explicit heading").FontFamily);
        Assert.Equal("Aptos", Assert.Single(runs, run => run.Text == "Body marker").FontFamily);
    }

    [Fact]
    public void StyleResolver_ParsesCompleteTypographyAttributes() {
        var block = new OfficeMarkupTextBoxBlock("Mixed case");
        block.SetAttribute("font-family", "Aptos");
        block.SetAttribute("font-size", "18pt");
        block.SetAttribute("bold", "true");
        block.SetAttribute("italic", "true");
        block.SetAttribute("underline", "wavy");
        block.SetAttribute("strikethrough", "double");
        block.SetAttribute("baseline", "superscript");
        block.SetAttribute("text-case", "toggle");
        block.SetAttribute("small-caps", "true");
        block.SetAttribute("color", "336699");
        block.SetAttribute("highlight", "#FFF2CC");

        var document = new OfficeMarkupDocument(OfficeMarkupProfile.Presentation);
        OfficeMarkupResolvedStyle style = Assert.IsType<OfficeMarkupResolvedStyle>(
            OfficeMarkupStyleResolver.Create(document).Resolve(block));

        Assert.Equal("Aptos", style.FontFamily);
        Assert.Equal(18, style.FontSize);
        Assert.True(style.Bold);
        Assert.True(style.Italic);
        Assert.Equal(OfficeTextDecorationStyle.Wavy, style.UnderlineStyle);
        Assert.Equal(OfficeTextDecorationStyle.Double, style.StrikethroughStyle);
        Assert.Equal(OfficeTextBaseline.Superscript, style.Baseline);
        Assert.Equal(OfficeTextCase.ToggleCase, style.TextCase);
        Assert.True(style.SmallCaps);
        Assert.Equal("#336699", style.TextColor);
        Assert.Equal("#FFF2CC", style.HighlightColor);
    }

    [Fact]
    public void WordExporter_AppliesRootAndNestedListTypographyInsideAndOutsideSections() {
        static OfficeMarkupListBlock CreateList() {
            var root = new OfficeMarkupListBlock(ordered: false);
            root.SetAttribute("font-family", "Consolas");
            root.SetAttribute("underline", "double");
            var rootItem = new OfficeMarkupListItem("Root item");
            var nested = new OfficeMarkupListBlock(ordered: false);
            nested.SetAttribute("italic", "true");
            nested.SetAttribute("color", "336699");
            nested.AddItem(new OfficeMarkupListItem("Nested item"));
            rootItem.AddBlock(nested);
            root.AddItem(rootItem);
            return root;
        }

        var source = new OfficeMarkupDocument(OfficeMarkupProfile.Document);
        source.AddBlock(CreateList());
        var section = new OfficeMarkupSectionBlock("Section");
        section.AddBlock(CreateList());
        source.AddBlock(section);

        OfficeIMO.OfficeConversionReport conversionReport5 = null!;
        using WordDocument word = source.ToWord(new() { OnReport = r => conversionReport5 = r });
        WordParagraphInfo[] paragraphs = word.Inspect().Sections
            .SelectMany(item => item.Elements).OfType<WordParagraphInfo>()
            .Where(item => item.Text.Contains("item", StringComparison.Ordinal))
            .ToArray();

        Assert.Equal(4, paragraphs.Length);
        Assert.All(paragraphs.Where(item => item.Text.Contains("Root", StringComparison.Ordinal)), paragraph => {
            WordRunInfo run = Assert.Single(paragraph.Runs);
            Assert.Equal("Consolas", run.FontFamily);
            Assert.Equal(OfficeTextDecorationStyle.Double, run.UnderlineStyle);
        });
        Assert.All(paragraphs.Where(item => item.Text.Contains("Nested", StringComparison.Ordinal)), paragraph => {
            WordRunInfo run = Assert.Single(paragraph.Runs);
            Assert.True(run.Italic);
            Assert.Equal(OfficeColor.Parse("336699"), run.Color);
        });
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task WordExporter_AppliesBlockTypographyAndCase(bool asynchronous) {
        var paragraph = new OfficeMarkupParagraphBlock("Mixed case");
        AddCommonStyle(paragraph, "double", "superscript", "uppercase");
        var source = new OfficeMarkupDocument(OfficeMarkupProfile.Document);
        source.AddBlock(paragraph);

        source.AddBlock(new OfficeMarkupExtensionBlock("custom", new Dictionary<string, string>(), "omitted"));
        var options = new MarkupWordExportOptions { IncludeUnsupportedBlocksAsText = false };
        string directory = Path.Combine(Path.GetTempPath(), "officeimo-markup-word-report-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(directory);
        try {
            string path = Path.Combine(directory, "output.docx");
            string destination = Path.Combine(directory, ".", "output.docx");
            OfficeConversionReport fileReport = asynchronous
                ? await source.SaveAsWordAsync(destination, options)
                : source.SaveAsWord(destination, options);
            Assert.Equal(Path.GetFullPath(path), fileReport.OutputPath);
            OfficeMarkupConversionReport native = Assert.IsType<OfficeMarkupConversionReport>(fileReport);
            Assert.Contains(native.NativeDiagnostics, diagnostic => diagnostic.LossKind == OfficeConversionLossKind.Omission);
            Assert.Contains(native.Diagnostics, diagnostic => diagnostic.LossKind == OfficeConversionLossKind.Omission);
            using WordDocument word = WordDocument.Load(path);
            WordParagraphInfo paragraphSnapshot = Assert.IsType<WordParagraphInfo>(
                Assert.Single(Assert.Single(word.Inspect().Sections).Elements));
            WordRunInfo run = Assert.Single(paragraphSnapshot.Runs);

            Assert.Equal("MIXED CASE", run.Text);
            Assert.True(run.Bold);
            Assert.True(run.Italic);
            Assert.Equal(OfficeTextDecorationStyle.Double, run.UnderlineStyle);
            Assert.Equal(OfficeTextDecorationStyle.Double, run.StrikethroughStyle);
            Assert.Equal(OfficeTextBaseline.Superscript, run.Baseline);
            Assert.Equal(OfficeCapitalization.SmallCaps, run.Capitalization);
            Assert.Equal(OfficeColor.Parse("336699"), run.Color);
            Assert.Equal(OfficeColor.Parse("FFF2CC"), run.BackgroundColor);

            using var output = new MemoryStream();
            OfficeConversionReport streamReport = asynchronous
                ? await source.SaveAsWordAsync(output, options)
                : source.SaveAsWord(output, options);
            Assert.Null(streamReport.OutputPath);
            Assert.True(output.CanWrite);
            OfficeMarkupConversionReport streamNative = Assert.IsType<OfficeMarkupConversionReport>(streamReport);
            Assert.Equal(native.NativeDiagnostics.Select(diagnostic => (diagnostic.Message, diagnostic.LossKind)),
                streamNative.NativeDiagnostics.Select(diagnostic => (diagnostic.Message, diagnostic.LossKind)));
            output.Position = 0;
            using WordDocument streamed = WordDocument.Load(output);
            Assert.Equal("MIXED CASE", Assert.Single(Assert.Single(streamed.Inspect().Sections).Elements.OfType<WordParagraphInfo>()).Text);
        } finally {
            Directory.Delete(directory, recursive: true);
        }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task ExcelExporter_AppliesNativeAccountingUnderlineScriptsAndCase(bool asynchronous) {
        var source = new OfficeMarkupDocument(OfficeMarkupProfile.Workbook);
        source.AddBlock(new OfficeMarkupSheetBlock("Data"));
        var range = new OfficeMarkupRangeBlock("A1") { Sheet = "Data" };
        range.Values = new[] { new[] { "Mixed case" } };
        source.AddBlock(range);
        var formatting = new OfficeMarkupFormattingBlock("A1");
        formatting.SetAttribute("sheet", "Data");
        formatting.SetAttribute("font", "Aptos");
        formatting.SetAttribute("font-size", "17pt");
        formatting.SetAttribute("bold", "true");
        formatting.SetAttribute("italic", "true");
        formatting.SetAttribute("underline", "double-accounting");
        formatting.SetAttribute("strikethrough", "true");
        formatting.SetAttribute("baseline", "subscript");
        formatting.SetAttribute("text-case", "toggle");
        formatting.SetAttribute("color", "336699");
        formatting.SetAttribute("highlight", "FFF2CC");
        source.AddBlock(formatting);

        source.AddBlock(new OfficeMarkupCodeBlock("text", "omitted"));
        var options = new MarkupExcelExportOptions();
        string directory = Path.Combine(Path.GetTempPath(), "officeimo-markup-excel-report-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(directory);
        try {
            string path = Path.Combine(directory, "output.xlsx");
            string destination = Path.Combine(directory, ".", "output.xlsx");
            OfficeConversionReport fileReport = asynchronous
                ? await source.SaveAsExcelAsync(destination, options)
                : source.SaveAsExcel(destination, options);
            Assert.Equal(Path.GetFullPath(path), fileReport.OutputPath);
            OfficeMarkupConversionReport native = Assert.IsType<OfficeMarkupConversionReport>(fileReport);
            Assert.Contains(native.NativeDiagnostics, diagnostic => diagnostic.LossKind == OfficeConversionLossKind.Omission);
            Assert.Contains(native.Diagnostics, diagnostic => diagnostic.LossKind == OfficeConversionLossKind.Omission);
            using ExcelDocument workbook = ExcelDocument.Load(path);
            ExcelSheet sheet = Assert.Single(workbook.Sheets);
            ExcelCellStyleInfo style = sheet.Cell(1, 1).GetStyle();

            Assert.Equal("mIXED CASE", sheet.Cell(1, 1).GetValue().Value?.ToString());
            Assert.Equal("Aptos", style.FontFamily);
            Assert.Equal(17D, style.FontSize?.ToPoints());
            Assert.True(style.Bold);
            Assert.True(style.Italic);
            Assert.Equal(OfficeTextDecorationStyle.DoubleAccounting, style.UnderlineStyle);
            Assert.True(style.Strikethrough);
            Assert.Equal(OfficeTextBaseline.Subscript, style.Baseline);
            Assert.Equal("336699", style.FontColor?.ToRgbHex());
            Assert.Equal("FFF2CC", style.FillColor?.ToRgbHex());

            using var output = new MemoryStream();
            OfficeConversionReport streamReport = asynchronous
                ? await source.SaveAsExcelAsync(output, options)
                : source.SaveAsExcel(output, options);
            Assert.Null(streamReport.OutputPath);
            Assert.True(output.CanWrite);
            OfficeMarkupConversionReport streamNative = Assert.IsType<OfficeMarkupConversionReport>(streamReport);
            Assert.Equal(native.NativeDiagnostics.Select(diagnostic => (diagnostic.Message, diagnostic.LossKind)),
                streamNative.NativeDiagnostics.Select(diagnostic => (diagnostic.Message, diagnostic.LossKind)));
            output.Position = 0;
            using ExcelDocument streamed = ExcelDocument.Load(output);
            Assert.Equal("mIXED CASE", streamed["Data"].Cell(1, 1).GetValue().Value?.ToString());
        } finally {
            Directory.Delete(directory, recursive: true);
        }
    }

    [Fact]
    public void PowerPointExporter_AppliesRunTypographyAndCase() {
        var textBox = new OfficeMarkupTextBoxBlock("Mixed case");
        AddCommonStyle(textBox, "wavy", "subscript", "lowercase");
        var slide = new OfficeMarkupSlideBlock();
        slide.AddBlock(textBox);
        var source = new OfficeMarkupDocument(OfficeMarkupProfile.Presentation);
        source.AddBlock(slide);

        OfficeIMO.OfficeConversionReport conversionReport8 = null!;
        using PowerPointDocument presentation = source.ToPowerPoint(new() { OnReport = r => conversionReport8 = r });
        PowerPointTextBox output = Assert.Single(Assert.Single(presentation.Slides).Shapes.OfType<PowerPointTextBox>(),
            box => box.Text.Contains("mixed case", StringComparison.Ordinal));
        PowerPointTextRun run = Assert.Single(Assert.Single(output.Paragraphs).Runs);

        Assert.Equal("mixed case", run.Text);
        Assert.True(run.Bold);
        Assert.True(run.Italic);
        Assert.Equal(OfficeTextDecorationStyle.Wavy, run.UnderlineStyle);
        Assert.Equal(OfficeTextDecorationStyle.Double, run.StrikethroughStyle);
        Assert.True(run.BaselinePercent < 0D);
        Assert.Equal(OfficeCapitalization.SmallCaps, run.Capitalization);
        Assert.Equal(OfficeColor.Parse("336699"), run.Color);
        Assert.Equal(OfficeColor.Parse("FFF2CC"), run.BackgroundColor);
    }

    private static void AddCommonStyle(OfficeMarkupNode node, string underline, string baseline, string textCase) {
        node.SetAttribute("font", "Aptos");
        node.SetAttribute("font-size", "18");
        node.SetAttribute("bold", "true");
        node.SetAttribute("italic", "true");
        node.SetAttribute("underline", underline);
        node.SetAttribute("strikethrough", "double");
        node.SetAttribute("baseline", baseline);
        node.SetAttribute("text-case", textCase);
        node.SetAttribute("small-caps", "true");
        node.SetAttribute("color", "336699");
        node.SetAttribute("highlight", "FFF2CC");
    }
}
