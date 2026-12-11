using System.Text;
using OfficeIMO.Excel;
using OfficeIMO.Excel.Pdf;
using OfficeIMO.Html;
using OfficeIMO.Html.Pdf;
using OfficeIMO.Markdown.Pdf;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.Pdf;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using PdfCore = OfficeIMO.Pdf;
using WordPdf = OfficeIMO.Word.Pdf;
using Xunit;
using static OfficeIMO.Pdf.PdfCreateOptionsFluent;
namespace OfficeIMO.Tests.Pdf;

public sealed class PdfConversionTypographyTests {
    private const string FamilyName = "OfficeIMO Converter Unicode";

    [Theory]
    [InlineData("word-to-pdf")]
    [InlineData("excel-to-pdf")]
    [InlineData("markdown-to-pdf")]
    [InlineData("html-to-pdf")]
    [InlineData("powerpoint-to-pdf")]
    public void ConversionAdapters_PreserveEmbeddedMultilingualTextWithToUnicodeMaps(string conversionPath) {
        string? fontPath = PdfComplianceTestFonts.FindLocalTrueTypeFont();
        if (fontPath == null) {
            return;
        }

        byte[] pdf;
        try {
            pdf = conversionPath switch {
                "word-to-pdf" => CreateWordPdf(fontPath),
                "excel-to-pdf" => CreateExcelPdf(fontPath),
                "markdown-to-pdf" => CreateMarkdownPdf(fontPath),
                "html-to-pdf" => CreateHtmlPdf(fontPath),
                "powerpoint-to-pdf" => CreatePowerPointPdf(fontPath),
                _ => throw new ArgumentOutOfRangeException(nameof(conversionPath), conversionPath, null)
            };
        } catch (ArgumentException exception) when (IsMissingEmbeddedGlyphFailure(exception)) {
            return;
        }

        string raw = Encoding.ASCII.GetString(pdf);
        string text = PdfCore.PdfReadDocument.Open(pdf).ExtractText();

        Assert.Contains("/Subtype /Type0", raw, StringComparison.Ordinal);
        Assert.Contains("/Encoding /Identity-H", raw, StringComparison.Ordinal);
        Assert.Contains("/ToUnicode", raw, StringComparison.Ordinal);
        Assert.Contains("/FontFile2", raw, StringComparison.Ordinal);
        Assert.Contains("Zażółć gęślą jaźń", text, StringComparison.Ordinal);
        Assert.Contains("Ελλάδα", text, StringComparison.Ordinal);
        Assert.Contains("Київ", text, StringComparison.Ordinal);

        WriteReviewArtifact("multilingual-" + conversionPath + ".pdf", pdf);
    }

    [Fact]
    public void MarkdownConversion_EmbeddedFontSubsetOutputIsDeterministicAcrossRuns() {
        string? fontPath = PdfComplianceTestFonts.FindLocalTrueTypeFont();
        if (fontPath == null) {
            return;
        }

        byte[] first;
        byte[] second;
        try {
            first = CreateMarkdownPdf(fontPath);
            second = CreateMarkdownPdf(fontPath);
        } catch (ArgumentException exception) when (IsMissingEmbeddedGlyphFailure(exception)) {
            return;
        }

        Assert.Equal(first, second);
    }

    [Fact]
    public void MarkdownConversion_ReportsMissingEmbeddedGlyphThroughPreflightExceptionBeforeThrowing() {
        string? fontPath = PdfComplianceTestFonts.FindLocalTrueTypeFont();
        if (fontPath == null) {
            return;
        }

        string unsupportedScalar = char.ConvertFromUtf32(0x10FFFF);
        var options = new MarkdownPdfExportOptions {
            ApplyDefaultTheme = false,
            ResourcePolicy = PdfCore.PdfResourcePolicy.CreatePortableDeterministic(),
            PdfOptions = CreatePdfOptions(fontPath)
        };

        using var source = OfficeIMO.Markdown.MarkdownDocument.Parse("# Missing Glyph\n\nUnsupported " + unsupportedScalar);
        OfficeConversionException failure = Assert.Throws<OfficeConversionException>(() => source.ToPdf(options));
        ArgumentException exception = Assert.IsAssignableFrom<ArgumentException>(failure.InnerException);
        var report = Assert.IsType<OfficeConversionReport>(failure.Report);
        Assert.Contains(report.Diagnostics, diagnostic => diagnostic.Code == (string?)exception.Data["code"]);
        Assert.True(IsMissingEmbeddedGlyphFailure(exception));
        Assert.Contains((string?)exception.Data["code"], new[] { "missing-embedded-font-glyph", "missing-embedded-font-fallback-glyph", "unsupported-text-glyph" });
        Assert.Equal("U+10FFFF", exception.Data["codePoint"]);
    }

    [Theory]
    [InlineData("word-to-pdf", "OfficeIMO.Word.Pdf", true)]
    [InlineData("word-to-pdf", "OfficeIMO.Word.Pdf", false)]
    [InlineData("excel-to-pdf", "OfficeIMO.Excel.Pdf", true)]
    [InlineData("excel-to-pdf", "OfficeIMO.Excel.Pdf", false)]
    [InlineData("markdown-to-pdf", "OfficeIMO.Markdown.Pdf", true)]
    [InlineData("markdown-to-pdf", "OfficeIMO.Markdown.Pdf", false)]
    [InlineData("powerpoint-to-pdf", "OfficeIMO.PowerPoint.Pdf", true)]
    [InlineData("powerpoint-to-pdf", "OfficeIMO.PowerPoint.Pdf", false)]
    public void ConversionAdapters_ReportOpenTypeFeatureWarningsForConfiguredEmbeddedFonts(string conversionPath, string expectedConverter, bool scalar) {
        string? fontPath = PdfComplianceTestFonts.FindBundledOpenTypeCffFont();
        if (fontPath == null) {
            return;
        }

        PdfCore.PdfConversionReport report = conversionPath switch {
            "word-to-pdf" => CreateWordOpenTypeReport(fontPath, scalar),
            "excel-to-pdf" => CreateExcelOpenTypeReport(fontPath, scalar),
            "markdown-to-pdf" => CreateMarkdownOpenTypeReport(fontPath, scalar),
            "powerpoint-to-pdf" => CreatePowerPointOpenTypeReport(fontPath, scalar),
            _ => throw new ArgumentOutOfRangeException(nameof(conversionPath), conversionPath, null)
        };

        if (scalar) {
            PdfCore.PdfConversionWarning warning = Assert.Single(report.Warnings.Where(item =>
                item.Code == "unsupported-font-ligature-substitution" &&
                item.Converter == expectedConverter).Take(1));
            Assert.Equal(PdfCore.PdfConversionWarningSeverity.Warning, warning.Severity);
            Assert.Equal("OpenType GSUB ligature", warning.Details["script"]);
            Assert.Equal("U+0066", warning.Details["codePoint"]);

            PdfCore.PdfConversionWarning markWarning = Assert.Single(report.Warnings.Where(item =>
                item.Code == "unsupported-mark-positioning-or-joiner-shaping" &&
                item.Converter == expectedConverter).Take(1));
            Assert.Equal(PdfCore.PdfConversionWarningSeverity.Warning, markWarning.Severity);
            Assert.Equal("combining-mark-or-joiner", markWarning.Details["script"]);
            Assert.Equal("U+0301", markWarning.Details["codePoint"]);
        } else {
            // The managed SourceSerif run now applies ligatures and mark
            // attachment; converters must not report those as unapplied.
            Assert.DoesNotContain(report.Warnings, item => item.Code is
                "unsupported-font-ligature-substitution" or "unsupported-mark-positioning-or-joiner-shaping");
        }
    }

    [Theory]
    [InlineData("word-to-pdf", "OfficeIMO.Word.Pdf")]
    [InlineData("excel-to-pdf", "OfficeIMO.Excel.Pdf")]
    [InlineData("markdown-to-pdf", "OfficeIMO.Markdown.Pdf")]
    [InlineData("powerpoint-to-pdf", "OfficeIMO.PowerPoint.Pdf")]
    public void ConversionAdapters_ReportComplexScriptWarningsWhenAutomaticShapingIsDisabled(string conversionPath, string expectedConverter) {
        PdfCore.PdfConversionReport report = conversionPath switch {
            "word-to-pdf" => CreateWordComplexScriptReport(allowMissingGlyphFailure: true),
            "excel-to-pdf" => CreateExcelComplexScriptReport(allowMissingGlyphFailure: true),
            "markdown-to-pdf" => CreateMarkdownComplexScriptReport(allowMissingGlyphFailure: true),
            "powerpoint-to-pdf" => CreatePowerPointComplexScriptReport(allowMissingGlyphFailure: true),
            _ => throw new ArgumentOutOfRangeException(nameof(conversionPath), conversionPath, null)
        };

        PdfCore.PdfConversionWarning bidiWarning = Assert.Single(report.Warnings.Where(item =>
            item.Code == "unsupported-bidirectional-text-layout" &&
            item.Converter == expectedConverter).Take(1));
        Assert.Equal(PdfCore.PdfConversionWarningSeverity.Warning, bidiWarning.Severity);
        Assert.Equal("right-to-left", bidiWarning.Details["script"]);
        Assert.Equal("U+0645", bidiWarning.Details["codePoint"]);

        PdfCore.PdfConversionWarning shapingWarning = Assert.Single(report.Warnings.Where(item =>
            item.Code == "unsupported-complex-script-shaping" &&
            item.Converter == expectedConverter).Take(1));
        Assert.Equal(PdfCore.PdfConversionWarningSeverity.Warning, shapingWarning.Severity);
        Assert.Equal("Arabic", shapingWarning.Details["script"]);
        Assert.Equal("U+0645", shapingWarning.Details["codePoint"]);
    }

    [Theory]
    [InlineData("word-to-pdf", "OfficeIMO.Word.Pdf")]
    [InlineData("excel-to-pdf", "OfficeIMO.Excel.Pdf")]
    [InlineData("markdown-to-pdf", "OfficeIMO.Markdown.Pdf")]
    [InlineData("powerpoint-to-pdf", "OfficeIMO.PowerPoint.Pdf")]
    public void ConversionAdapters_ReportScriptSpecificLineBreakingWarningsForGeneratedText(string conversionPath, string expectedConverter) {
        const string khmerText = "ភាសាខ្មែរ";
        PdfCore.PdfConversionReport report = conversionPath switch {
            "word-to-pdf" => CreateWordComplexScriptReport(khmerText, allowMissingGlyphFailure: true),
            "excel-to-pdf" => CreateExcelComplexScriptReport(khmerText, allowMissingGlyphFailure: true),
            "markdown-to-pdf" => CreateMarkdownComplexScriptReport(khmerText, allowMissingGlyphFailure: true),
            "powerpoint-to-pdf" => CreatePowerPointComplexScriptReport(khmerText, allowMissingGlyphFailure: true),
            _ => throw new ArgumentOutOfRangeException(nameof(conversionPath), conversionPath, null)
        };

        Assert.True(report.Warnings.Any(item => item.Code == "unsupported-script-specific-line-breaking"),
            "Expected Khmer line-breaking diagnostics. Actual: " + string.Join("; ", report.Warnings.Select(item => item.ToString())));

        PdfCore.PdfConversionWarning warning = Assert.Single(report.Warnings.Where(item =>
            item.Code == "unsupported-script-specific-line-breaking" &&
            item.Converter == expectedConverter).Take(1));
        Assert.Equal(PdfCore.PdfConversionWarningSeverity.Warning, warning.Severity);
        Assert.Equal("Khmer", warning.Details["script"]);
        Assert.Equal("U+1797", warning.Details["codePoint"]);
    }

    private static PdfCore.PdfCreateOptions CreatePdfOptions(string fontPath) =>
        new PdfCore.PdfCreateOptions {
                CompressContentStreams = false,
                CompressEmbeddedFonts = false,
                PageSetup = {
                    Size = new global::OfficeIMO.Pdf.PdfPageSize(global::OfficeIMO.OfficeLength.Points(520), global::OfficeIMO.OfficeLength.Points(420)),
                    Margins = { Left = global::OfficeIMO.OfficeLength.Points(36), Right = global::OfficeIMO.OfficeLength.Points(36), Top = global::OfficeIMO.OfficeLength.Points(36), Bottom = global::OfficeIMO.OfficeLength.Points(36) }
                },
                DefaultFontSize = global::OfficeIMO.OfficeLength.Points(10)
            }
            .FontFamily(FamilyName, fontPath);

    // PowerPoint pages take the slide size and place their own margins, so its options carry fonts only.
    private static PdfCore.PdfCreateOptions CreateSlidePdfOptions(string fontPath) =>
        new PdfCore.PdfCreateOptions {
                CompressContentStreams = false,
                CompressEmbeddedFonts = false,
                DefaultFontSize = global::OfficeIMO.OfficeLength.Points(10)
            }
            .FontFamily(FamilyName, fontPath);

    private static byte[] CreateWordPdf(string fontPath) {
        string directory = Path.Combine(Path.GetTempPath(), "OfficeIMO.Pdf.Typography", Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(directory);
        try {
            string documentPath = Path.Combine(directory, "multilingual.docx");
            using WordDocument document = WordDocument.Create(documentPath);
            document.AddParagraph("Converter typography report");
            document.AddParagraph("Zażółć gęślą jaźń");
            WordTable table = document.AddTable(3, 2);
            table.Rows[0].Cells[0].Paragraphs[0].Text = "Region";
            table.Rows[0].Cells[1].Paragraphs[0].Text = "Signal";
            table.Rows[1].Cells[0].Paragraphs[0].Text = "Ελλάδα";
            table.Rows[1].Cells[1].Paragraphs[0].Text = "Athens";
            table.Rows[2].Cells[0].Paragraphs[0].Text = "Україна";
            table.Rows[2].Cells[1].Paragraphs[0].Text = "Київ";
            document.Save();

            return (document.ToPdf(new WordPdf.WordPdfExportOptions {
                PdfOptions = CreatePdfOptions(fontPath),
                ResourcePolicy = PdfCore.PdfResourcePolicy.CreatePortableDeterministic(),
                IncludePageNumbers = false
            })).ToBytes();
        } finally {
            if (Directory.Exists(directory)) {
                Directory.Delete(directory, recursive: true);
            }
        }
    }

    private static byte[] CreateExcelPdf(string fontPath) {
        string directory = Path.Combine(Path.GetTempPath(), "OfficeIMO.Pdf.Typography", Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(directory);
        try {
            string workbookPath = Path.Combine(directory, "multilingual.xlsx");
            using ExcelDocument document = ExcelDocument.Create(workbookPath, new ExcelCreateOptions { FirstSheetName = "Report" });
            ExcelSheet sheet = document.Sheets[0];
            sheet.ColumnWidth(1, ExcelColumnWidth.Characters(32));
            sheet.Cell(1, 1).Value("Converter typography report");
            sheet.Cell(2, 1).Value("Zażółć gęślą jaźń");
            sheet.Cell(3, 1).Value("Ελλάδα");
            sheet.Cell(4, 1).Value("Київ");
            // This fixture tests font embedding and mapping, independently of default-row clipping.
            for (int row = 1; row <= 4; row++) {
                sheet.RowHeight(row, ExcelColumnWidth.Length(OfficeIMO.OfficeLength.Points(30)));
                sheet.Cell(row, 1).VerticalAlignment(ExcelVerticalAlignment.Top);
            }
            document.Save();

            var options = new ExcelPdfExportOptions {
                PdfOptions = CreatePdfOptions(fontPath),
                ResourcePolicy = PdfCore.PdfResourcePolicy.CreatePortableDeterministic(),
                IncludeSheetHeadings = false
            };
            PdfCore.PdfDocumentConversionResult result = document.ConvertToPdfWithEvidence(options);
            byte[] pdf = result.ToBytes();
            Assert.DoesNotContain(result.Warnings, warning => warning.Severity != PdfCore.PdfConversionWarningSeverity.Information);
            return pdf;
        } finally {
            if (Directory.Exists(directory)) {
                Directory.Delete(directory, recursive: true);
            }
        }
    }

    private static byte[] CreateMarkdownPdf(string fontPath) {
        var options = new MarkdownPdfExportOptions {
            ApplyDefaultTheme = false,
            ResourcePolicy = PdfCore.PdfResourcePolicy.CreatePortableDeterministic(),
            PdfOptions = CreatePdfOptions(fontPath)
        };
        PdfCore.PdfDocumentConversionResult result = OfficeIMO.Markdown.MarkdownDocument.Parse("""
# Converter typography report

Zażółć gęślą jaźń

| Region | Signal |
| --- | --- |
| Ελλάδα | Athens |
| Україна | Київ |
""").ConvertToPdfWithEvidence(options);

        byte[] pdf = result.ToBytes();
        Assert.DoesNotContain(result.Warnings, warning => warning.Severity != PdfCore.PdfConversionWarningSeverity.Information);
        return pdf;
    }

    private static byte[] CreateHtmlPdf(string fontPath) {
        var options = new HtmlPdfExportOptions();
        options.PdfOptions.RegisterNamedFontFamily(PdfCore.PdfEmbeddedFontFamily.FromFiles(FamilyName, fontPath));
        options.PdfOptions.FontFamily = FamilyName;

        byte[] pdf = HtmlConversionDocument.Parse("""
<html>
  <body>
    <h1>Converter typography report</h1>
    <p>Zażółć gęślą jaźń</p>
    <table>
      <tr><th>Region</th><th>Signal</th></tr>
      <tr><td>Ελλάδα</td><td>Athens</td></tr>
      <tr><td>Україна</td><td>Київ</td></tr>
    </table>
  </body>
</html>
""").ConvertToPdfWithEvidence(options).ToBytes();

        return pdf;
    }

    private static byte[] CreatePowerPointPdf(string fontPath) {
        using var stream = new MemoryStream();
        using PowerPointDocument presentation = PowerPointDocument.Create(stream);
        presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(520),OfficeIMO.OfficeLength.Points(320));
        PowerPointSlide slide = presentation.AddSlide();
        PowerPointTextBox title = slide.AddTextBox("Converter typography report",global::OfficeIMO.OfficeLength.Points(32),global::OfficeIMO.OfficeLength.Points(26),global::OfficeIMO.OfficeLength.Points(280),global::OfficeIMO.OfficeLength.Points(28));
        title.FontFamily = FamilyName;
        title.FontSize = global::OfficeIMO.OfficeLength.Points(14);
        PowerPointTextBox polish = slide.AddTextBox("Zażółć gęślą jaźń",global::OfficeIMO.OfficeLength.Points(32),global::OfficeIMO.OfficeLength.Points(70),global::OfficeIMO.OfficeLength.Points(250),global::OfficeIMO.OfficeLength.Points(28));
        polish.FontFamily = FamilyName;
        polish.FontSize = global::OfficeIMO.OfficeLength.Points(12);
        PowerPointTable table = slide.AddTable(3,2,global::OfficeIMO.OfficeLength.Points(32),global::OfficeIMO.OfficeLength.Points(118),global::OfficeIMO.OfficeLength.Points(280),global::OfficeIMO.OfficeLength.Points(98));
        table.GetCell(0, 0).Text = "Region";
        table.GetCell(0, 1).Text = "Signal";
        table.GetCell(1, 0).Text = "Ελλάδα";
        table.GetCell(1, 1).Text = "Athens";
        table.GetCell(2, 0).Text = "Україна";
        table.GetCell(2, 1).Text = "Київ";
        for (int row = 0; row < table.Rows.Count; row++)
            for (int column = 0; column < table.Columns.Count; column++) table.GetCell(row, column).FontFamily = FamilyName;

        var options = new PowerPointPdfExportOptions {
            ResourcePolicy = PdfCore.PdfResourcePolicy.CreatePortableDeterministic(),
            PdfOptions = CreateSlidePdfOptions(fontPath)
        };
        PdfCore.PdfDocumentConversionResult result = presentation.ConvertToPdfWithEvidence(options);
        byte[] pdf = result.ToBytes();
        Assert.DoesNotContain(result.Warnings, warning => warning.Severity != PdfCore.PdfConversionWarningSeverity.Information);
        return pdf;
    }

    private static PdfCore.PdfCreateOptions CreateOpenTypePdfOptions(string fontPath, bool scalar, bool slides = false) {
        PdfCore.PdfCreateOptions options = slides ? CreateSlidePdfOptions(fontPath) : CreatePdfOptions(fontPath);
        if (scalar) options.TextShapingMode = PdfCore.PdfTextShapingMode.UnicodeScalar;
        return options;
    }

    private static PdfCore.PdfConversionReport CreateWordOpenTypeReport(string fontPath, bool scalar) {
        string directory = Path.Combine(Path.GetTempPath(), "OfficeIMO.Pdf.Typography", Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(directory);
        try {
            string documentPath = Path.Combine(directory, "opentype.docx");
            using WordDocument document = WordDocument.Create(documentPath);
            document.AddParagraph("office cafe\u0301");
            document.Save();

            var options = new WordPdf.WordPdfExportOptions {
                PdfOptions = CreateOpenTypePdfOptions(fontPath, scalar),
                IncludePageNumbers = false
            };
            PdfCore.PdfDocumentConversionResult result = document.ConvertToPdfWithEvidence(options);
            return CompleteOpenTypeReport(result, scalar);
        } finally {
            if (Directory.Exists(directory)) {
                Directory.Delete(directory, recursive: true);
            }
        }
    }

    private static PdfCore.PdfConversionReport CreateExcelOpenTypeReport(string fontPath, bool scalar) {
        string directory = Path.Combine(Path.GetTempPath(), "OfficeIMO.Pdf.Typography", Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(directory);
        try {
            string workbookPath = Path.Combine(directory, "opentype.xlsx");
            using ExcelDocument document = ExcelDocument.Create(workbookPath, new ExcelCreateOptions { FirstSheetName = "Report" });
            document.Sheets[0].Cell(1, 1).Value("office cafe\u0301");
            document.Sheets[0].Cell(1, 1).FontFamily(FamilyName);
            document.Save();

            var options = new ExcelPdfExportOptions {
                PdfOptions = CreateOpenTypePdfOptions(fontPath, scalar)
                    .RegisterNamedFontFamily(PdfCore.PdfEmbeddedFontFamily.FromFiles(FamilyName, fontPath)),
                IncludeSheetHeadings = false
            };
            PdfCore.PdfDocumentConversionResult result = document.ConvertToPdfWithEvidence(options);
            return CompleteOpenTypeReport(result, scalar);
        } finally {
            if (Directory.Exists(directory)) {
                Directory.Delete(directory, recursive: true);
            }
        }
    }

    private static PdfCore.PdfConversionReport CreateMarkdownOpenTypeReport(string fontPath, bool scalar) {
        var options = new MarkdownPdfExportOptions {
            ApplyDefaultTheme = false,
            PdfOptions = CreateOpenTypePdfOptions(fontPath, scalar)
        };
        PdfCore.PdfDocumentConversionResult result = OfficeIMO.Markdown.MarkdownDocument.Parse("office cafe\u0301").ConvertToPdfWithEvidence(options);
        return CompleteOpenTypeReport(result, scalar);
    }

    private static PdfCore.PdfConversionReport CreatePowerPointOpenTypeReport(string fontPath, bool scalar) {
        using var stream = new MemoryStream();
        using PowerPointDocument presentation = PowerPointDocument.Create(stream);
        presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(520),OfficeIMO.OfficeLength.Points(320));
        PowerPointTextBox textBox = presentation.AddSlide().AddTextBox("office cafe\u0301",global::OfficeIMO.OfficeLength.Points(32),global::OfficeIMO.OfficeLength.Points(32),global::OfficeIMO.OfficeLength.Points(220),global::OfficeIMO.OfficeLength.Points(32));
        textBox.FontFamily = FamilyName;
        textBox.FontSize = global::OfficeIMO.OfficeLength.Points(14);
        textBox.FontFamily = FamilyName;

        var options = new PowerPointPdfExportOptions {
            PdfOptions = CreateOpenTypePdfOptions(fontPath, scalar, slides: true)
        };
        PdfCore.PdfDocumentConversionResult result = presentation.ConvertToPdfWithEvidence(options);
        return CompleteOpenTypeReport(result, scalar);
    }

    private static PdfCore.PdfConversionReport CompleteOpenTypeReport(
        PdfCore.PdfDocumentConversionResult result, bool scalar) {
        byte[] bytes = result.ToBytes();
        Assert.NotEmpty(bytes);
        if (!scalar) {
            // Inspect the adapter's saved PDF, not only its warning inventory:
            // an NFC glyph/attached mark still retains the exact NFD source.
            Assert.Contains("office cafe\u0301", PdfCore.PdfReadDocument.Open(bytes).ExtractText(), StringComparison.Ordinal);
        }
        return result.Report;
    }

    private static PdfCore.PdfConversionReport CreateWordComplexScriptReport(string text = "مرحبا", bool allowMissingGlyphFailure = false) {
        string directory = Path.Combine(Path.GetTempPath(), "OfficeIMO.Pdf.Typography", Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(directory);
        try {
            string documentPath = Path.Combine(directory, "complex-script.docx");
            using WordDocument document = WordDocument.Create(documentPath);
            document.AddParagraph(text);
            document.Save();

            var options = new WordPdf.WordPdfExportOptions {
                PdfOptions = new PdfCore.PdfCreateOptions { TextShapingMode = PdfCore.PdfTextShapingMode.UnicodeScalar },
                IncludePageNumbers = false
            };
            PdfCore.PdfDocumentConversionResult? result = null;
            AssertRenderAttempt(() => (result = document.ConvertToPdfWithEvidence(options)).ToBytes(), allowMissingGlyphFailure);
            return result?.Report ?? new PdfCore.PdfConversionReport();
        } finally {
            if (Directory.Exists(directory)) {
                Directory.Delete(directory, recursive: true);
            }
        }
    }

    private static PdfCore.PdfConversionReport CreateExcelComplexScriptReport(string text = "مرحبا", bool allowMissingGlyphFailure = false) {
        string directory = Path.Combine(Path.GetTempPath(), "OfficeIMO.Pdf.Typography", Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(directory);
        try {
            string workbookPath = Path.Combine(directory, "complex-script.xlsx");
            using ExcelDocument document = ExcelDocument.Create(workbookPath, new ExcelCreateOptions { FirstSheetName = "Report" });
            document.Sheets[0].Cell(1, 1).Value(text);
            document.Save();

            var options = new ExcelPdfExportOptions {
                PdfOptions = new PdfCore.PdfCreateOptions { TextShapingMode = PdfCore.PdfTextShapingMode.UnicodeScalar },
                IncludeSheetHeadings = false
            };
            PdfCore.PdfDocumentConversionResult result = document.ConvertToPdfWithEvidence(options);
            AssertRenderAttempt(() => result.ToBytes(), allowMissingGlyphFailure);
            return result.Report;
        } finally {
            if (Directory.Exists(directory)) {
                Directory.Delete(directory, recursive: true);
            }
        }
    }

    private static PdfCore.PdfConversionReport CreateMarkdownComplexScriptReport(string text = "مرحبا", bool allowMissingGlyphFailure = false) {
        var options = new MarkdownPdfExportOptions {
            PdfOptions = new PdfCore.PdfCreateOptions { TextShapingMode = PdfCore.PdfTextShapingMode.UnicodeScalar },
            ApplyDefaultTheme = false
        };
        PdfCore.PdfDocumentConversionResult? result = null;
        AssertRenderAttempt(() => (result = OfficeIMO.Markdown.MarkdownDocument.Parse(text).ConvertToPdfWithEvidence(options)).ToBytes(), allowMissingGlyphFailure);
        return result?.Report ?? new PdfCore.PdfConversionReport();
    }

    private static PdfCore.PdfConversionReport CreatePowerPointComplexScriptReport(string text = "مرحبا", bool allowMissingGlyphFailure = false) {
        using var stream = new MemoryStream();
        using PowerPointDocument presentation = PowerPointDocument.Create(stream);
        presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(520),OfficeIMO.OfficeLength.Points(320));
        PowerPointTextBox textBox = presentation.AddSlide().AddTextBox(text,global::OfficeIMO.OfficeLength.Points(32),global::OfficeIMO.OfficeLength.Points(32),global::OfficeIMO.OfficeLength.Points(220),global::OfficeIMO.OfficeLength.Points(32));
        textBox.FontSize = global::OfficeIMO.OfficeLength.Points(14);

        var options = new PowerPointPdfExportOptions {
            PdfOptions = new PdfCore.PdfCreateOptions { TextShapingMode = PdfCore.PdfTextShapingMode.UnicodeScalar }
        };
        PdfCore.PdfDocumentConversionResult? result = null;
        AssertRenderAttempt(() => (result = presentation.ConvertToPdfWithEvidence(options)).ToBytes(), allowMissingGlyphFailure);
        return result?.Report ?? new PdfCore.PdfConversionReport();
    }

    private static void AssertRenderAttempt(Func<byte[]> action, bool allowMissingGlyphFailure = false) {
        Exception? exception = Record.Exception(() => {
            byte[] pdf = action();
            Assert.NotEmpty(pdf);
        });

        if (exception == null) {
            return;
        }

        if (allowMissingGlyphFailure &&
            exception is ArgumentException argumentException &&
            IsMissingEmbeddedGlyphFailure(argumentException)) {
            return;
        }

        throw exception;
    }

    private static bool IsMissingEmbeddedGlyphFailure(ArgumentException exception) {
        if (exception.Data["code"] is string code &&
            (string.Equals(code, "missing-embedded-font-glyph", StringComparison.Ordinal) ||
             string.Equals(code, "missing-embedded-font-fallback-glyph", StringComparison.Ordinal))) {
            return true;
        }

        return exception.Message.Contains("not covered by the embedded TrueType font", StringComparison.Ordinal) ||
               exception.Message.Contains("cannot be encoded with embedded TrueType font", StringComparison.Ordinal) ||
               exception.Message.Contains("not covered by any embedded font fallback candidate", StringComparison.Ordinal) ||
               exception.Message.Contains("Embedded Unicode fonts are required for this text", StringComparison.Ordinal);
    }

    private static void WriteReviewArtifact(string fileName, byte[] bytes) {
        string? outputDirectory = Environment.GetEnvironmentVariable("OFFICEIMO_PDF_VISUAL_REVIEW_OUTPUT");
        if (string.IsNullOrWhiteSpace(outputDirectory)) {
            return;
        }

        Directory.CreateDirectory(outputDirectory);
        File.WriteAllBytes(Path.Combine(outputDirectory, fileName), bytes);
    }
}
