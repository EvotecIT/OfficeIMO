using System.IO.Compression;
using System.Text;
using System.Text.Json;
using OfficeIMO.Drawing;
using OfficeIMO.Excel;
using OfficeIMO.Pdf;
using OfficeIMO.PowerPoint;
using OfficeIMO.Web.Converter.Models;
using OfficeIMO.Web.Converter.Services;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Web.Converter.Tests;

public sealed class BrowserConversionServiceTests {
    private readonly BrowserConversionService _service = new();

    [Fact]
    public void RouteCatalog_HasUniqueCustomerRoutes() {
        Assert.Equal("docx-pdf", ConversionRouteCatalog.Default.Id);
        Assert.Equal(
            ConversionRouteCatalog.All.Count,
            ConversionRouteCatalog.All.Select(static route => route.Id).Distinct(StringComparer.OrdinalIgnoreCase).Count());
        Assert.All(ConversionRouteCatalog.All, static route => {
            Assert.False(string.IsNullOrWhiteSpace(route.Source));
            Assert.False(string.IsNullOrWhiteSpace(route.Target));
            Assert.False(string.IsNullOrWhiteSpace(route.EnginePath));
            Assert.False(string.IsNullOrWhiteSpace(route.SupportLabel));
            Assert.False(string.IsNullOrWhiteSpace(route.KnownLimitations));
        });
        Assert.Equal(
            OfficeConversionCapabilityCatalog.BrowserRoutes.Select(static route => route.Id),
            ConversionRouteCatalog.All.Select(static route => route.Id));
        Assert.Equal("Advanced support", ConversionRouteCatalog.Find("pptx-pdf").SupportLabel);
        Assert.Equal("Targeted support", ConversionRouteCatalog.Find("pdf-html").SupportLabel);
        Assert.Equal("PDF to review HTML", ConversionRouteCatalog.Find("pdf-html").Title);
        Assert.Equal("Positioned review projection", ConversionRouteCatalog.Find("pdf-html").OutputModel);
    }

    [Fact]
    public void HtmlToPdf_UsesSharedRendererAndReturnsTaggedPortableArtifact() {
        ConversionResult result = _service.ConvertText(
            ConversionRouteCatalog.Find("html-pdf"),
            "<html lang='en-US'><head><title>Browser HTML</title></head><body><main><h1>Ready</h1><p>Local conversion</p><ul><li>One</li></ul><table><tr><th scope='col'>State</th></tr><tr><td>Green</td></tr></table></main></body></html>",
            BrowserPdfProfileCatalog.Accessible);

        Assert.Equal("application/pdf", result.ContentType);
        Assert.Equal("officeimo-html.pdf", result.FileName);
        PdfReadDocument readback = PdfReadDocument.Open(result.Bytes);
        Assert.True(readback.HasTaggedContent);
        Assert.Equal("en-US", readback.CatalogLanguage);
        Assert.Contains("Ready", readback.ExtractText(), StringComparison.Ordinal);
        PdfTaggedContentInfo tagged = Assert.IsType<PdfTaggedContentInfo>(readback.TaggedContent);
        Assert.Contains("H1", tagged.StructureTypes);
        Assert.Contains("P", tagged.StructureTypes);
        Assert.Contains("L", tagged.StructureTypes);
        Assert.Contains("Table", tagged.StructureTypes);
        Assert.Contains("TH", tagged.StructureTypes);
        Assert.Contains("TD", tagged.StructureTypes);

        PdfComplianceProofReport proof = PdfDocument.Load(result.Bytes)
            .AssessComplianceProof(PdfComplianceProfile.PdfUa1);
        Assert.True(proof.HasArtifactEvidence);
        Assert.Equal(result.Bytes.LongLength, proof.ArtifactSizeBytes);
        Assert.True(proof.IsInternallyReady, string.Join(Environment.NewLine, proof.BlockingRequirements.Select(static item => item.Diagnostic)));
        Assert.True(proof.ReadyForExternalValidation);
        Assert.Equal("MissingExternalValidation", proof.ProofStatus);
        Assert.Contains(PdfExternalValidatorKind.PdfUaValidator, proof.MissingExternalValidators);
        Assert.NotNull(result.CompanionReport);
        Assert.Contains("OfficeIMO.Html.Pdf", Encoding.UTF8.GetString(result.CompanionReport!.Bytes), StringComparison.Ordinal);
    }

    [Fact]
    public void HtmlToPdf_PreservesAdvancedManagedEngineContentThroughTheBrowserSurface() {
        const string embeddedSvg = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 80 28'><defs>"
            + "<filter id='shadow'><feDropShadow dx='2' dy='1' stdDeviation='1' flood-color='navy'/></filter></defs>"
            + "<rect x='1' y='1' width='20' height='20' rx='3' fill='orange' filter='url(#shadow)'/>"
            + "<foreignObject x='27' y='2' width='49' height='20'><div xmlns='http://www.w3.org/1999/xhtml' "
            + "style='font:10px/16px Arial;color:navy;background:#ddffdd'>BrowserForeign</div></foreignObject></svg>";
        string html = "<style>body{font:12px/16px Arial}.shadow{text-shadow:1px 1px 1px #99a}"
            + ".vertical{writing-mode:vertical-rl;height:96px;margin:0}"
            + "li::marker{content:'✓ ';color:green}</style>"
            + "<p class='shadow'>BrowserShadow</p><h2 class='vertical'>VerticalWeb</h2>"
            + "<ul><li>BrowserMarker</li></ul>"
            + embeddedSvg.Replace("<svg ", "<svg aria-label='Advanced vector proof' style='width:240px;height:84px' ", StringComparison.Ordinal);

        ConversionResult result = _service.ConvertText(
            ConversionRouteCatalog.Find("html-pdf"),
            html,
            BrowserPdfProfileCatalog.Faithful);

        string text = PdfReadDocument.Open(result.Bytes).ExtractText();
        string compactText = string.Concat(text.Where(static character => !char.IsWhiteSpace(character)));
        Assert.Contains("BrowserShadow", compactText, StringComparison.Ordinal);
        Assert.Contains("VerticalWeb", compactText, StringComparison.Ordinal);
        Assert.Contains("BrowserMarker", compactText, StringComparison.Ordinal);
        Assert.Contains("BrowserForeign", compactText, StringComparison.Ordinal);
        Assert.NotNull(result.CompanionReport);
        string report = Encoding.UTF8.GetString(result.CompanionReport!.Bytes);
        Assert.DoesNotContain("HtmlRenderSvgContentUnsupported", report, StringComparison.Ordinal);
        Assert.DoesNotContain("HtmlRenderSvgRasterFallback", report, StringComparison.Ordinal);
        Assert.DoesNotContain("HtmlRenderTextShadowValueUnsupported", report, StringComparison.Ordinal);
    }

    [Fact]
    public void HtmlPdfProfile_UsesThePinnedFacesForLayoutAndPdfPainting() {
        var options = BrowserPortablePdfProfile.CreateHtmlOptions(BrowserPdfProfileCatalog.Faithful);
        string[] compatibleAliases = [
            "Arial",
            "Helvetica",
            "Calibri",
            "Aptos",
            "Segoe UI",
            "Tahoma",
            "Verdana",
            "sans",
            "sans-serif",
            "ui-sans-serif",
            "system-ui",
            "-apple-system",
            "BlinkMacSystemFont",
            "Times",
            "Times Roman",
            "Times-Roman",
            "Times New Roman",
            "serif",
            "Courier",
            "Courier New",
            "monospace",
            "ui-monospace"
        ];
        string[] symbolAliases = [
            "Symbol",
            "ZapfDingbats",
            "Zapf Dingbats"
        ];

        Assert.Equal(BrowserPortablePdfProfile.DefaultLayoutFontFamilies, options.DefaultFontFamily);
        Assert.Equal(7 + compatibleAliases.Length * 4 + symbolAliases.Length, options.Fonts.Faces.Count);
        Assert.Equal(4, options.Fonts.Faces.Count(face => face.FamilyName == BrowserPortablePdfProfile.DefaultFontFamily));
        Assert.Single(options.Fonts.Faces, face => face.FamilyName == BrowserPortablePdfProfile.JapaneseFallbackFontFamily);
        Assert.Single(options.Fonts.Faces, face => face.FamilyName == BrowserPortablePdfProfile.ArabicFallbackFontFamily);
        Assert.Single(options.Fonts.Faces, face => face.FamilyName == BrowserPortablePdfProfile.SymbolFallbackFontFamily);
        Assert.Equal(
            [OfficeFontStyle.Regular, OfficeFontStyle.Bold, OfficeFontStyle.Italic, OfficeFontStyle.Bold | OfficeFontStyle.Italic],
            options.Fonts.Faces
                .Where(face => face.FamilyName == BrowserPortablePdfProfile.DefaultFontFamily)
                .Select(face => face.Style)
                .ToArray());
        Assert.True(options.Fonts.TryMeasureText(
            "Layout boundary",
            16D,
            options.DefaultFontFamily,
            OfficeFontStyle.Regular,
            out double defaultWidth));
        Assert.True(defaultWidth > 0D);
        foreach (string alias in compatibleAliases) {
            Assert.Equal(4, options.Fonts.Faces.Count(face => face.FamilyName == alias));
            Assert.True(options.Fonts.TryMeasureText(
                "Layout boundary",
                16D,
                alias,
                OfficeFontStyle.Regular,
                out double aliasWidth));
            Assert.Equal(defaultWidth, aliasWidth, 10);
        }
        foreach (string alias in symbolAliases) {
            Assert.Single(options.Fonts.Faces, face => face.FamilyName == alias);
            Assert.True(options.Fonts.TryMeasureText(
                "⌚",
                16D,
                alias,
                OfficeFontStyle.Regular,
                out double symbolWidth));
            Assert.True(symbolWidth > 0D);
        }
        IReadOnlyList<OfficeFontFallbackRun> fallbackRuns = options.Fonts.PlanFallbackRuns(
            "Latin 日本語 العربية ⌚",
            options.DefaultFontFamily,
            OfficeFontStyle.Regular);
        Assert.Contains(fallbackRuns, run => run.FamilyName == BrowserPortablePdfProfile.JapaneseFallbackFontFamily);
        Assert.Contains(fallbackRuns, run => run.FamilyName == BrowserPortablePdfProfile.ArabicFallbackFontFamily);
        Assert.Contains(fallbackRuns, run => run.FamilyName == BrowserPortablePdfProfile.SymbolFallbackFontFamily);
        foreach (string alias in compatibleAliases) {
            IReadOnlyList<OfficeFontFallbackRun> aliasFallbackRuns = options.Fonts.PlanFallbackRuns(
                "Latin 日本語 العربية ⌚",
                alias,
                OfficeFontStyle.Regular);
            Assert.Contains(aliasFallbackRuns, run => run.FamilyName == BrowserPortablePdfProfile.JapaneseFallbackFontFamily);
            Assert.Contains(aliasFallbackRuns, run => run.FamilyName == BrowserPortablePdfProfile.ArabicFallbackFontFamily);
            Assert.Contains(aliasFallbackRuns, run => run.FamilyName == BrowserPortablePdfProfile.SymbolFallbackFontFamily);
        }
        Assert.Equal(BrowserPortablePdfProfile.DefaultFontFamily, options.PdfOptions.FontFamily);
    }

    [Fact]
    public void HtmlPdfProfile_ReusesImmutablePdfFontFamiliesAcrossConversions() {
        var first = BrowserPortablePdfProfile.CreateHtmlOptions(BrowserPdfProfileCatalog.Faithful);
        var second = BrowserPortablePdfProfile.CreateHtmlOptions(BrowserPdfProfileCatalog.Accessible);

        Assert.Equal(BrowserPortablePdfProfile.DefaultFontFamily, first.PdfOptions.FontFamily);
        Assert.Equal(BrowserPortablePdfProfile.DefaultFontFamily, second.PdfOptions.FontFamily);
        PdfEmbeddedFontFamily defaultFamily = first.PdfOptions.NamedFontFamilies[BrowserPortablePdfProfile.DefaultFontFamily];
        Assert.Same(defaultFamily, second.PdfOptions.NamedFontFamilies[BrowserPortablePdfProfile.DefaultFontFamily]);
        Assert.Same(
            first.PdfOptions.NamedFontFamilies[BrowserPortablePdfProfile.JapaneseFallbackFontFamily],
            second.PdfOptions.NamedFontFamilies[BrowserPortablePdfProfile.JapaneseFallbackFontFamily]);
        Assert.Same(
            first.PdfOptions.NamedFontFamilies[BrowserPortablePdfProfile.ArabicFallbackFontFamily],
            second.PdfOptions.NamedFontFamilies[BrowserPortablePdfProfile.ArabicFallbackFontFamily]);
        Assert.Same(
            first.PdfOptions.NamedFontFamilies[BrowserPortablePdfProfile.SymbolFallbackFontFamily],
            second.PdfOptions.NamedFontFamilies[BrowserPortablePdfProfile.SymbolFallbackFontFamily]);
    }

    [Fact]
    public void HtmlToPdf_CommonJapaneseTextUsesBoundedEmbeddedFallback() {
        const string japanese = "日本語の文書です。東京都で品質を確認します。";

        ConversionResult result = _service.ConvertText(
            ConversionRouteCatalog.Find("html-pdf"),
            $"<html lang='ja'><head><title>日本語</title></head><body><h1>日本語</h1><p>{japanese}</p></body></html>",
            BrowserPdfProfileCatalog.Faithful);

        PdfReadDocument readback = PdfReadDocument.Open(result.Bytes);
        Assert.Equal("ja", readback.CatalogLanguage);
        Assert.Contains(japanese, readback.ExtractText(), StringComparison.Ordinal);
        Assert.Contains("OfficeIMOJapaneseCommon", OfficeIMO.TestSupport.PdfSyntaxText.Read(result.Bytes), StringComparison.Ordinal);
    }

    [Fact]
    public void HtmlToPdf_ArchivalProfileCreatesInternallyReadyPdfA2BArtifact() {
        ConversionResult result = _service.ConvertText(
            ConversionRouteCatalog.Find("html-pdf"),
            "<html lang='ja'><head><title>日本語の保存版</title></head><body><h1>日本語の保存版</h1><p>東京都で品質を確認します。</p></body></html>",
            BrowserPdfProfileCatalog.Archival);

        PdfComplianceProofReport proof = PdfDocument.Load(result.Bytes)
            .AssessComplianceProof(PdfComplianceProfile.PdfA2B);

        Assert.Equal(BrowserPdfProfileKind.Archival, result.Profile?.Kind);
        Assert.True(proof.HasArtifactEvidence);
        Assert.True(proof.IsInternallyReady, string.Join(Environment.NewLine, proof.BlockingRequirements.Select(static item => item.Diagnostic)));
        Assert.True(proof.ReadyForExternalValidation);
        Assert.Equal("MissingExternalValidation", proof.ProofStatus);
        Assert.Contains(PdfExternalValidatorKind.VeraPdf, proof.MissingExternalValidators);

        string? proofOutput = Environment.GetEnvironmentVariable("OFFICEIMO_BROWSER_PDF_COMPLIANCE_OUTPUT");
        if (!string.IsNullOrWhiteSpace(proofOutput)) {
            Directory.CreateDirectory(proofOutput);
            File.WriteAllBytes(Path.Combine(proofOutput, "officeimo-browser-pdfa-2b.pdf"), result.Bytes);
        }
    }

    [Fact]
    public void MarkdownToHtml_ReturnsPreviewAndDownload() {
        var route = ConversionRouteCatalog.Find("markdown-html");
        var result = _service.ConvertText(route, "# Status\n\n**Ready**");

        Assert.Equal("text/html;charset=utf-8", result.ContentType);
        Assert.Equal("officeimo-markdown.html", result.FileName);
        Assert.Contains("<h1", result.HtmlPreview, StringComparison.OrdinalIgnoreCase);
        Assert.Contains("Ready", result.Text, StringComparison.Ordinal);
    }

    [Fact]
    public void HtmlToMarkdown_UsesSharedHtmlDocument() {
        var route = ConversionRouteCatalog.Find("html-markdown");
        var result = _service.ConvertText(route, "<h1>Status</h1><p>Ready</p>");

        Assert.Equal("text/markdown;charset=utf-8", result.ContentType);
        Assert.Contains("# Status", result.Text, StringComparison.Ordinal);
        Assert.Contains("Ready", result.Text, StringComparison.Ordinal);
    }

    [Fact]
    public void MarkdownToWord_ReturnsOpenXmlPackage() {
        var route = ConversionRouteCatalog.Find("markdown-docx");
        var result = _service.ConvertText(route, "# Status\n\nReady");

        Assert.Equal("officeimo-markdown.docx", result.FileName);
        Assert.True(result.Bytes.Length > 4);
        Assert.Equal((byte)'P', result.Bytes[0]);
        Assert.Equal((byte)'K', result.Bytes[1]);
    }

    [Fact]
    public void TextConversion_RejectsInputBeyondBrowserLimit() {
        var route = ConversionRouteCatalog.Find("markdown-html");
        string oversized = new('a', BrowserConversionService.MaxTextInputChars + 1);

        var exception = Assert.Throws<ArgumentOutOfRangeException>(() => _service.ConvertText(route, oversized));

        Assert.Contains("browser converter", exception.Message, StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public void WordConversion_RejectsCompressedPackageBomb() {
        var route = ConversionRouteCatalog.Find("docx-pdf");
        byte[] bytes = CreateHighlyCompressedPackage();
        var document = new SelectedDocument("unsafe.docx", ".docx", "DOCX", bytes.LongLength, bytes);

        Assert.Throws<OfficeLimitExceededException>(() => _service.ConvertFile(route, document, limitExcelRows: false));
    }

    [Fact]
    public void BrowserPackageSecurity_RejectsExpandedWorksheetBeyondBrowserPartLimit() {
        byte[] bytes = CreateExpandedWorksheetPackage();
        OfficePackageSecurityOptions options = BrowserConversionService.CreateBrowserPackageSecurity();

        OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() =>
            OfficePackageSecurityInspector.Validate(bytes, options));

        Assert.True(bytes.LongLength < BrowserConversionService.MaxPackageBytes);
        Assert.Equal(32L * 1024L * 1024L, options.MaxPartUncompressedBytes);
        Assert.Equal(128L * 1024L * 1024L, options.MaxTotalUncompressedBytes);
        Assert.Equal(nameof(OfficePackageSecurityOptions.MaxPartUncompressedBytes), exception.LimitName);
    }

    [Fact]
    public void ExcelBrowserReadPlan_AutomaticallyBoundsSparseWorksheetBeyondBrowserCellBudget() {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Data");
        sheet.Cell(1, 1).Value("First");
        sheet.Cell(300, 200).Value("Last");

        BrowserConversionService.ExcelBrowserReadPlan plan =
            BrowserConversionService.CreateExcelBrowserReadPlan(document, previewRequested: false);

        Assert.True(plan.UsesBoundedRead);
        Assert.True(plan.WasAutomaticallyBounded);
        Assert.Equal(250, plan.MaxRowsPerSheet);
    }

    [Fact]
    public void ExcelBrowserReadPlan_LeavesNormalWorksheetUnboundedUnlessPreviewIsRequested() {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Data");
        sheet.Cell(1, 1).Value("Name");
        sheet.Cell(2, 2).Value("Value");

        BrowserConversionService.ExcelBrowserReadPlan fullPlan =
            BrowserConversionService.CreateExcelBrowserReadPlan(document, previewRequested: false);
        BrowserConversionService.ExcelBrowserReadPlan previewPlan =
            BrowserConversionService.CreateExcelBrowserReadPlan(document, previewRequested: true);

        Assert.False(fullPlan.UsesBoundedRead);
        Assert.False(fullPlan.WasAutomaticallyBounded);
        Assert.Null(fullPlan.MaxRowsPerSheet);
        Assert.True(previewPlan.UsesBoundedRead);
        Assert.False(previewPlan.WasAutomaticallyBounded);
        Assert.Equal(250, previewPlan.MaxRowsPerSheet);
    }

    [Fact]
    public void WordConversion_UsesFullBrowserShapingWithoutFalseDegradationWarnings() {
        using WordDocument source = WordDocument.Create();
        source.AddParagraph("مرحبا");
        byte[] bytes = source.ToBytes();
        var document = new SelectedDocument("complex-script.docx", ".docx", "DOCX", bytes.LongLength, bytes);

        ConversionResult result = _service.ConvertFile(
            ConversionRouteCatalog.Find("docx-pdf"),
            document,
            limitExcelRows: false);

        Assert.DoesNotContain(result.Warnings, warning =>
            warning.Contains("unsupported-bidirectional-text-layout", StringComparison.Ordinal));
        Assert.DoesNotContain(result.Warnings, warning =>
            warning.Contains("unsupported-complex-script-shaping", StringComparison.Ordinal));
        Assert.Equal("Faithful", result.FidelityStatus);
        Assert.NotNull(result.CompanionReport);
        Assert.Contains("NotoSansArabic", OfficeIMO.TestSupport.PdfSyntaxText.Read(result.Bytes), StringComparison.Ordinal);
    }

    [Fact]
    public void WordConversion_DoesNotInjectPageNumbers() {
        using WordDocument source = WordDocument.Create();
        source.AddParagraph("Faithful browser conversion");
        byte[] bytes = source.ToBytes();
        var document = new SelectedDocument("faithful.docx", ".docx", "DOCX", bytes.LongLength, bytes);

        ConversionResult result = _service.ConvertFile(
            ConversionRouteCatalog.Find("docx-pdf"),
            document,
            limitExcelRows: false);

        string text = PdfReadDocument.Open(result.Bytes).ExtractText();
        Assert.Contains("Faithful browser conversion", text, StringComparison.Ordinal);
        Assert.DoesNotContain("Page 1", text, StringComparison.Ordinal);
        Assert.True(PdfReadDocument.Open(result.Bytes).HasTaggedContent);

        BrowserConversionArtifact report = Assert.IsType<BrowserConversionArtifact>(result.CompanionReport);
        using JsonDocument manifest = JsonDocument.Parse(report.Bytes);
        JsonElement root = manifest.RootElement;
        Assert.Equal("officeimo-browser-compact-2026.08", root.GetProperty("fontPack").GetProperty("id").GetString());
        Assert.Equal(
            "7cf393d8573f2cfeb6628defe7f5a08f95182bad204a5ab8182d74bad5a61cdf",
            root.GetProperty("fontPack").GetProperty("fingerprint").GetString());
        Assert.Contains(
            root.GetProperty("fontPack").GetProperty("coverage").EnumerateArray(),
            coverage => coverage.GetString()?.Contains("common Japanese text", StringComparison.Ordinal) == true);
        JsonElement substitutions = root.GetProperty("fontPack").GetProperty("substitutions");
        Assert.Contains(
            substitutions.EnumerateArray(),
            substitution =>
                substitution.GetProperty("source").GetString() == "Calibri Light" &&
                substitution.GetProperty("target").GetString() == "Carlito" &&
                substitution.GetProperty("impact").GetString() == "Compatible");
        Assert.Contains(
            substitutions.EnumerateArray(),
            substitution =>
                substitution.GetProperty("source").GetString() == "Symbol" &&
                substitution.GetProperty("target").GetString() == "Noto Sans Symbols 2" &&
                substitution.GetProperty("impact").GetString() == "LayoutSensitive");
        Assert.True(root.GetProperty("output").GetProperty("tagged").GetBoolean());
        Assert.Equal(result.FidelityStatus, root.GetProperty("fidelityStatus").GetString());
        Assert.False(string.IsNullOrWhiteSpace(root.GetProperty("conversionId").GetString()));
        Assert.DoesNotContain(
            root.GetProperty("warnings").EnumerateArray(),
            warning => warning.GetProperty("severity").GetString() != "Information");
        Assert.DoesNotContain(
            result.StructuredWarnings,
            warning => warning.Severity != "Information");
    }

    [Fact]
    public void WordConversion_ClassifiesCompatibleAndLayoutSensitiveFontSubstitutions() {
        using WordDocument source = WordDocument.Create();
        source.AddParagraph("Compatible business text").FontFamily = "Calibri Light";
        source.AddParagraph("✓").FontFamily = "Symbol";
        byte[] bytes = source.ToBytes();
        var document = new SelectedDocument("substitutions.docx", ".docx", "DOCX", bytes.LongLength, bytes);

        ConversionResult result = _service.ConvertFile(
            ConversionRouteCatalog.Find("docx-pdf"),
            document,
            limitExcelRows: false);

        ConversionWarningView compatible = Assert.Single(
            result.StructuredWarnings,
            warning =>
                warning.Code == "font-family-substitution" &&
                warning.Message.Contains("'Calibri Light'", StringComparison.Ordinal));
        ConversionWarningView symbol = Assert.Single(
            result.StructuredWarnings,
            warning =>
                warning.Code == "font-family-substitution" &&
                warning.Message.Contains("'Symbol'", StringComparison.Ordinal));

        Assert.Equal("Information", compatible.Severity);
        Assert.False(compatible.CanChangePagination);
        Assert.Contains("'Carlito'", compatible.Message, StringComparison.Ordinal);
        Assert.Equal("Warning", symbol.Severity);
        Assert.True(symbol.CanChangePagination);
        Assert.Contains("'Noto Sans Symbols 2'", symbol.Message, StringComparison.Ordinal);
        Assert.Equal("FaithfulWithSubstitutions", result.FidelityStatus);
        Assert.Contains("NotoSansSymbols2", OfficeIMO.TestSupport.PdfSyntaxText.Read(result.Bytes), StringComparison.Ordinal);
    }

    [Fact]
    public void WordConversion_CompatibleSubstitutionRemainsFaithful() {
        using WordDocument source = WordDocument.Create();
        source.AddParagraph("Compatible business text").FontFamily = "Calibri";
        byte[] bytes = source.ToBytes();
        var document = new SelectedDocument("compatible.docx", ".docx", "DOCX", bytes.LongLength, bytes);

        ConversionResult result = _service.ConvertFile(
            ConversionRouteCatalog.Find("docx-pdf"),
            document,
            limitExcelRows: false);

        ConversionWarningView warning = Assert.Single(result.StructuredWarnings,
            item => item.Code == "font-family-substitution");
        Assert.Equal("font-family-substitution", warning.Code);
        Assert.Equal("Information", warning.Severity);
        Assert.False(warning.CanChangePagination);
        Assert.Equal("Faithful", result.FidelityStatus);
        Assert.Contains("Carlito", OfficeIMO.TestSupport.PdfSyntaxText.Read(result.Bytes), StringComparison.Ordinal);
        using JsonDocument manifest = JsonDocument.Parse(result.CompanionReport!.Bytes);
        JsonElement manifestWarning = Assert.Single(manifest.RootElement.GetProperty("warnings").EnumerateArray(),
            item => item.GetProperty("code").GetString() == "font-family-substitution");
        Assert.Equal("Information", manifestWarning.GetProperty("severity").GetString());
        Assert.False(manifestWarning.GetProperty("canChangePagination").GetBoolean());
    }

    [Fact]
    public void WordConversion_PreservesBusinessDocumentStructureAndReadingOrder() {
        byte[] bytes = CreateBusinessDocument();
        var document = new SelectedDocument("business-report.docx", ".docx", "DOCX", bytes.LongLength, bytes);

        ConversionResult result = _service.ConvertFile(
            ConversionRouteCatalog.Find("docx-pdf"),
            document,
            limitExcelRows: false);

        PdfDocument pdf = PdfDocument.Load(new System.IO.MemoryStream(result.Bytes));
        var pdfInfo = pdf.Inspect();
        PdfTaggedContentInfo tagged = Assert.IsType<PdfTaggedContentInfo>(pdfInfo.TaggedContent);
        Assert.Equal("en-US", pdfInfo.CatalogLanguage);
        Assert.Contains("H1", tagged.StructureTypes);
        Assert.Contains("P", tagged.StructureTypes);
        Assert.Contains("L", tagged.StructureTypes);
        Assert.Contains("LI", tagged.StructureTypes);
        Assert.Contains("Table", tagged.StructureTypes);
        Assert.Contains("TH", tagged.StructureTypes);
        Assert.Contains("TD", tagged.StructureTypes);

        string text = pdf.ExtractText();
        Assert.True(text.IndexOf("Delivery status", StringComparison.Ordinal) <
                    text.IndexOf("Review owner", StringComparison.Ordinal));
        Assert.True(text.IndexOf("Review owner", StringComparison.Ordinal) <
                    text.IndexOf("Workstream", StringComparison.Ordinal));
    }

    [Fact]
    public void WordConversion_IsDeterministicForTheSameInputAndPortableProfile() {
        byte[] bytes = CreateBusinessDocument();
        var document = new SelectedDocument("deterministic.docx", ".docx", "DOCX", bytes.LongLength, bytes);
        ConversionRoute route = ConversionRouteCatalog.Find("docx-pdf");

        ConversionResult first = _service.ConvertFile(route, document, limitExcelRows: false);
        ConversionResult second = _service.ConvertFile(route, document, limitExcelRows: false);
        var renamedDocument = new SelectedDocument("renamed.docx", ".docx", "DOCX", bytes.LongLength, bytes);
        ConversionResult renamed = _service.ConvertFile(route, renamedDocument, limitExcelRows: false);

        Assert.Equal(first.Bytes, second.Bytes);
        Assert.Equal(first.FidelityStatus, second.FidelityStatus);
        Assert.Equal(first.Warnings, second.Warnings);
        using JsonDocument firstReport = JsonDocument.Parse(first.CompanionReport!.Bytes);
        using JsonDocument secondReport = JsonDocument.Parse(second.CompanionReport!.Bytes);
        Assert.Equal(
            firstReport.RootElement.GetProperty("conversionId").GetString(),
            secondReport.RootElement.GetProperty("conversionId").GetString());
        Assert.Equal(
            firstReport.RootElement.GetProperty("output").GetProperty("sha256").GetString(),
            secondReport.RootElement.GetProperty("output").GetProperty("sha256").GetString());
        using JsonDocument renamedReport = JsonDocument.Parse(renamed.CompanionReport!.Bytes);
        Assert.False(first.Bytes.SequenceEqual(renamed.Bytes));
        Assert.NotEqual(
            firstReport.RootElement.GetProperty("conversionId").GetString(),
            renamedReport.RootElement.GetProperty("conversionId").GetString());
    }

    [Fact]
    public void PdfProfiles_ExposeAccessibleAndDiagnosticContracts() {
        using WordDocument source = WordDocument.Create();
        source.AddParagraph("Profile contract");
        byte[] bytes = source.ToBytes();
        var document = new SelectedDocument("profile.docx", ".docx", "DOCX", bytes.LongLength, bytes);
        ConversionRoute route = ConversionRouteCatalog.Find("docx-pdf");

        ConversionResult accessible = _service.ConvertFile(
            route,
            document,
            limitExcelRows: false,
            BrowserPdfProfileCatalog.Accessible);
        ConversionResult diagnostic = _service.ConvertFile(
            route,
            document,
            limitExcelRows: false,
            BrowserPdfProfileCatalog.Diagnostic);

        Assert.Equal("accessible", accessible.Profile?.Id);
        Assert.Contains("pdfuaid:part", Encoding.UTF8.GetString(accessible.Bytes), StringComparison.Ordinal);
        BrowserConversionArtifact overlay = Assert.IsType<BrowserConversionArtifact>(diagnostic.DebugOverlay);
        Assert.Equal("profile.page-1.layout.svg", overlay.FileName);
        Assert.Contains("<svg", Encoding.UTF8.GetString(overlay.Bytes), StringComparison.Ordinal);
        using JsonDocument manifest = JsonDocument.Parse(diagnostic.CompanionReport!.Bytes);
        Assert.Equal(
            "diagnostic",
            manifest.RootElement.GetProperty("engine").GetProperty("profile").GetProperty("id").GetString());
        Assert.True(manifest.RootElement.GetProperty("performance").GetProperty("peakRetainedCompletedPayloadBytes").GetInt64() > 0);
        Assert.True(manifest.RootElement.GetProperty("performance").GetProperty("isForwardOnlyObjectSerialization").GetBoolean());
        Assert.False(manifest.RootElement.GetProperty("performance").GetProperty("isForwardOnlyLayout").GetBoolean());
    }

    [Fact]
    public void AccessiblePdfProfile_PreservesTheWordSourceLanguage() {
        using WordDocument source = WordDocument.Create();
        source.Settings.Language = "pl-PL";
        source.AddParagraph("Dokument dostępny");
        byte[] bytes = source.ToBytes();
        var document = new SelectedDocument("dostepny.docx", ".docx", "DOCX", bytes.LongLength, bytes);

        ConversionResult accessible = _service.ConvertFile(
            ConversionRouteCatalog.Find("docx-pdf"),
            document,
            limitExcelRows: false,
            BrowserPdfProfileCatalog.Accessible);

        Assert.Equal("pl-PL", PdfReadDocument.Open(accessible.Bytes).CatalogLanguage);
    }

    [Fact]
    public void SupportBundle_ExcludesDocumentContentUnlessExplicitlyIncluded() {
        using WordDocument source = WordDocument.Create();
        source.AddParagraph("Private customer content marker");
        byte[] bytes = source.ToBytes();
        var document = new SelectedDocument("private-name.docx", ".docx", "DOCX", bytes.LongLength, bytes);
        ConversionResult result = _service.ConvertFile(
            ConversionRouteCatalog.Find("docx-pdf"),
            document,
            limitExcelRows: false);

        BrowserConversionArtifact safe = _service.CreateSupportBundle(result);
        using var safeStream = new MemoryStream(safe.Bytes);
        using var safeArchive = new ZipArchive(safeStream, ZipArchiveMode.Read);
        Assert.Equal(["README.txt", "support-summary.json"], safeArchive.Entries.Select(static entry => entry.FullName).ToArray());
        Assert.DoesNotContain("private-name", Encoding.UTF8.GetString(safe.Bytes), StringComparison.Ordinal);
        Assert.DoesNotContain("Private customer content marker", Encoding.UTF8.GetString(safe.Bytes), StringComparison.Ordinal);

        BrowserConversionArtifact explicitContent = _service.CreateSupportBundle(
            result,
            includeDocumentContent: true);
        using var contentStream = new MemoryStream(explicitContent.Bytes);
        using var contentArchive = new ZipArchive(contentStream, ZipArchiveMode.Read);
        Assert.Contains(contentArchive.Entries, static entry => entry.FullName == "content/source.docx");
        Assert.Contains(contentArchive.Entries, static entry => entry.FullName == "content/result.pdf");
    }

    [Fact]
    public void SupportBundle_UsesTheExactTextSnapshotBoundToTheConversionResult() {
        const string original = "<html lang='en'><body><p>Original snapshot marker</p></body></html>";
        string editor = original;
        ConversionResult result = _service.ConvertText(
            ConversionRouteCatalog.Find("html-pdf"),
            editor);
        editor = "<html lang='en'><body><p>Edited after conversion</p></body></html>";

        BrowserConversionArtifact bundle = _service.CreateSupportBundle(
            result,
            includeDocumentContent: true);
        using var stream = new MemoryStream(bundle.Bytes);
        using var archive = new ZipArchive(stream, ZipArchiveMode.Read);
        ZipArchiveEntry source = Assert.Single(
            archive.Entries,
            static entry => entry.FullName == "content/source.html");
        using var reader = new StreamReader(source.Open(), Encoding.UTF8);
        string bundledSource = reader.ReadToEnd();

        Assert.Equal(original, bundledSource);
        Assert.DoesNotContain(editor, bundledSource, StringComparison.Ordinal);
    }

    [Fact]
    public void ExcelConversion_UsesThePortableTaggedPdfProfile() {
        using ExcelDocument workbook = ExcelDocument.Create();
        var sheet = workbook.AddSheet("Delivery");
        sheet.Cell(1, 1).Value("Workstream").FontFamily("Calibri Light");
        sheet.Cell(1, 2).Value("Status");
        sheet.Cell(2, 1).Value("Platform");
        sheet.Cell(2, 2).Value("Ready");
        Assert.Equal("Calibri Light", sheet.Cell(1, 1).GetStyle().FontFamily);
        Assert.True(sheet.Cell(1, 1).GetStyle().IsFontFamilyExplicit);
        byte[] bytes = workbook.ToBytes();
        using (ExcelDocument reloaded = ExcelDocument.Load(new MemoryStream(bytes))) {
            Assert.Equal("Calibri Light", reloaded.Sheets[0].Cell(1, 1).GetStyle().FontFamily);
            Assert.True(reloaded.Sheets[0].Cell(1, 1).GetStyle().IsFontFamilyExplicit);
        }
        var document = new SelectedDocument("delivery.xlsx", ".xlsx", "XLSX", bytes.LongLength, bytes);

        ConversionResult result = _service.ConvertFile(
            ConversionRouteCatalog.Find("xlsx-pdf"),
            document,
            limitExcelRows: false);

        PdfDocument pdf = PdfDocument.Load(new System.IO.MemoryStream(result.Bytes));
        Assert.True(pdf.Inspect().HasTaggedContent);
        Assert.Contains("Workstream", pdf.ExtractText(), StringComparison.Ordinal);
        Assert.Contains("Platform", pdf.ExtractText(), StringComparison.Ordinal);
        ConversionWarningView fontSubstitution = Assert.Single(
            result.StructuredWarnings,
            warning =>
                warning.Code == "font-family-substitution" &&
                warning.Message.Contains("'Calibri Light'", StringComparison.Ordinal));
        Assert.Equal("Information", fontSubstitution.Severity);
        Assert.False(fontSubstitution.CanChangePagination);
        Assert.Contains("'Carlito'", fontSubstitution.Message, StringComparison.Ordinal);
        BrowserConversionArtifact report = Assert.IsType<BrowserConversionArtifact>(result.CompanionReport);
        Assert.Equal("delivery.conversion.json", report.FileName);
        Assert.Contains("OfficeIMO.Excel.Pdf", Encoding.UTF8.GetString(report.Bytes), StringComparison.Ordinal);

        ConversionResult limitedResult = _service.ConvertFile(
            ConversionRouteCatalog.Find("xlsx-pdf"),
            document,
            limitExcelRows: true);
        using JsonDocument unlimitedManifest = JsonDocument.Parse(report.Bytes);
        using JsonDocument limitedManifest = JsonDocument.Parse(limitedResult.CompanionReport!.Bytes);
        Assert.NotEqual(
            unlimitedManifest.RootElement.GetProperty("conversionId").GetString(),
            limitedManifest.RootElement.GetProperty("conversionId").GetString());
        Assert.Equal(
            "maxRowsPerSheet=unlimited",
            unlimitedManifest.RootElement.GetProperty("engine").GetProperty("optionProfile").GetString());
        Assert.Equal(
            "maxRowsPerSheet=250;mode=requested-browser-preview",
            limitedManifest.RootElement.GetProperty("engine").GetProperty("optionProfile").GetString());
    }

    [Fact]
    public void ExcelSample_ContainsAStructuredTableAndRendersItOnOnePdfPage() {
        string samplePath = Path.Combine(AppContext.BaseDirectory, "samples", "basic.xlsx");
        byte[] bytes = File.ReadAllBytes(samplePath);
        using (ExcelDocument workbook = ExcelDocument.Load(new MemoryStream(bytes))) {
            ExcelTableInfo table = Assert.Single(workbook.GetTables());
            Assert.Equal("DeliveryOverview", table.Name);
            Assert.Equal("A4:E10", table.Range);
            Assert.Equal(
                ["Workstream", "Owner", "Status", "Budget", "Target date"],
                table.Columns.Select(static column => column.Name).ToArray());
        }

        ConversionResult result = _service.ConvertFile(
            ConversionRouteCatalog.Find("xlsx-pdf"),
            new SelectedDocument("OfficeIMO-Table.xlsx", ".xlsx", "XLSX", bytes.LongLength, bytes),
            limitExcelRows: false);

        PdfDocument pdf = PdfDocument.Load(new System.IO.MemoryStream(result.Bytes));
        Assert.Single(pdf.Pages);
        Assert.Contains("OfficeIMO delivery overview", pdf.ExtractText(), StringComparison.Ordinal);
        Assert.Contains("PDF workbench", pdf.ExtractText(), StringComparison.Ordinal);
        Assert.Contains("Production rollout", pdf.ExtractText(), StringComparison.Ordinal);
        var pdfInfo = pdf.Inspect();
        Assert.True(pdfInfo.HasTaggedContent);
        PdfTaggedContentInfo tagged = Assert.IsType<PdfTaggedContentInfo>(pdfInfo.TaggedContent);
        Assert.Contains("Table", tagged.StructureTypes);
        Assert.Contains("TH", tagged.StructureTypes);
        Assert.Contains("TD", tagged.StructureTypes);
    }

    [Fact]
    public void PowerPointConversion_UsesThePortableTaggedPdfProfile() {
        using PowerPointDocument presentation = PowerPointDocument.Create();
        PowerPointTextBox textBox = presentation.AddSlide().AddTextBox("Delivery readiness", OfficeIMO.OfficeLength.Points(36), OfficeIMO.OfficeLength.Points(36), OfficeIMO.OfficeLength.Points(320), OfficeIMO.OfficeLength.Points(64));
        textBox.FontFamily = "Calibri";
        byte[] bytes = presentation.ToBytes();
        var document = new SelectedDocument("readiness.pptx", ".pptx", "PPTX", bytes.LongLength, bytes);

        ConversionResult result = _service.ConvertFile(
            ConversionRouteCatalog.Find("pptx-pdf"),
            document,
            limitExcelRows: false);

        PdfDocument pdf = PdfDocument.Load(new System.IO.MemoryStream(result.Bytes));
        Assert.True(pdf.Inspect().HasTaggedContent);
        Assert.Contains("Delivery readiness", pdf.ExtractText(), StringComparison.Ordinal);
        ConversionWarningView fontSubstitution = Assert.Single(
            result.StructuredWarnings,
            warning =>
                warning.Code == "font-family-substitution" &&
                warning.Message.Contains("'Calibri'", StringComparison.Ordinal));
        Assert.Equal("Information", fontSubstitution.Severity);
        Assert.False(fontSubstitution.CanChangePagination);
        Assert.Contains("'Carlito'", fontSubstitution.Message, StringComparison.Ordinal);
        BrowserConversionArtifact report = Assert.IsType<BrowserConversionArtifact>(result.CompanionReport);
        Assert.Equal("readiness.conversion.json", report.FileName);
        Assert.Contains("OfficeIMO.PowerPoint.Pdf", Encoding.UTF8.GetString(report.Bytes), StringComparison.Ordinal);
    }

    [Fact]
    public void PowerPointSample_ProvesVisibleMultiFeaturePdfOutput() {
        string samplePath = Path.Combine(AppContext.BaseDirectory, "samples", "conversion-proof.pptx");
        byte[] bytes = File.ReadAllBytes(samplePath);
        using (PowerPointDocument presentation = PowerPointDocument.Load(new MemoryStream(bytes))) {
            Assert.Equal(2, presentation.Slides.Count);
            Assert.Contains(presentation.Slides, slide => slide.Shapes.OfType<PowerPointTable>().Any());
            Assert.Contains(presentation.Slides, slide => slide.Shapes.OfType<PowerPointChart>().Any());
        }

        ConversionResult result = _service.ConvertFile(
            ConversionRouteCatalog.Find("pptx-pdf"),
            new SelectedDocument("OfficeIMO-Conversion-Proof.pptx", ".pptx", "PPTX", bytes.LongLength, bytes),
            limitExcelRows: false);

        PdfDocument pdf = PdfDocument.Load(new System.IO.MemoryStream(result.Bytes));
        Assert.Equal(2, pdf.Pages.Count);
        string text = pdf.ExtractText();
        Assert.Contains("OfficeIMO conversion proof", text, StringComparison.Ordinal);
        Assert.Contains("Browser workbench", text, StringComparison.Ordinal);
        Assert.Contains("Quarterly conversion volume", text, StringComparison.Ordinal);
        Assert.DoesNotContain(result.StructuredWarnings, warning => warning.Code == "invalid-shape-bounds");
        Assert.DoesNotContain(result.StructuredWarnings, warning => warning.Code == "text-box-overflow");
        Assert.True(result.Bytes.Length > 10_000, "The showcase PDF should contain visible page content, not an empty shell.");
    }

    private static byte[] CreateBusinessDocument() {
        using WordDocument source = WordDocument.Create();
        WordParagraph heading = source.AddParagraph("Delivery status");
        heading.Style = WordParagraphStyle.Heading1;
        source.AddParagraph("The current review is ready for customer acceptance.");
        WordList list = source.AddList(WordListStyle.Bulleted);
        list.AddItem("Review owner");
        list.AddItem("Acceptance criteria");
        WordTable table = source.AddTable(2, 2, WordTableStyle.TableGrid);
        table.Rows[0].Cells[0].Paragraphs[0].Text = "Workstream";
        table.Rows[0].Cells[1].Paragraphs[0].Text = "Status";
        table.Rows[1].Cells[0].Paragraphs[0].Text = "Platform";
        table.Rows[1].Cells[1].Paragraphs[0].Text = "Ready";
        return source.ToBytes();
    }

    private static byte[] CreateHighlyCompressedPackage() {
        using var buffer = new MemoryStream();
        using (var archive = new ZipArchive(buffer, ZipArchiveMode.Create, leaveOpen: true)) {
            ZipArchiveEntry contentTypes = archive.CreateEntry("[Content_Types].xml", CompressionLevel.Optimal);
            using (var writer = new StreamWriter(contentTypes.Open())) {
                writer.Write("<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\" />");
            }

            ZipArchiveEntry oversizedPart = archive.CreateEntry("word/document.xml", CompressionLevel.Optimal);
            using var stream = oversizedPart.Open();
            byte[] repeated = new byte[2 * 1024 * 1024];
            Array.Fill(repeated, (byte)'A');
            stream.Write(repeated);
        }
        return buffer.ToArray();
    }

    private static byte[] CreateExpandedWorksheetPackage() {
        using var buffer = new MemoryStream();
        using (var archive = new ZipArchive(buffer, ZipArchiveMode.Create, leaveOpen: true)) {
            ZipArchiveEntry contentTypes = archive.CreateEntry("[Content_Types].xml", CompressionLevel.Optimal);
            using (var writer = new StreamWriter(contentTypes.Open())) {
                writer.Write("<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\" />");
            }

            ZipArchiveEntry worksheet = archive.CreateEntry("xl/worksheets/sheet1.xml", CompressionLevel.Optimal);
            using Stream stream = worksheet.Open();
            var random = new Random(1729);
            byte[] block = new byte[64 * 1024];
            for (int blockIndex = 0; blockIndex < 640; blockIndex++) {
                random.NextBytes(block);
                for (int index = 0; index < block.Length; index++) {
                    block[index] = (byte)('A' + (block[index] & 0x07));
                }
                stream.Write(block);
            }
        }
        return buffer.ToArray();
    }
}
