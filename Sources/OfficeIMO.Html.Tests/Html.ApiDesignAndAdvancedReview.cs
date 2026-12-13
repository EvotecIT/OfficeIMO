using OfficeIMO.Excel;
using OfficeIMO.Excel.Html;
using OfficeIMO.Drawing;
using OfficeIMO.Html;
using OfficeIMO.Html.Pdf;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.Html;
using OfficeIMO.Word.Html;
using OfficeIMO.Word;
using OfficeIMO.Rtf;
using DocumentFormat.OpenXml.Wordprocessing;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Html {
    [Fact]
    public void OfficeHtmlExportOptions_UseSourceSpecificProfilesAndRejectCrossFormatCompatibilityValues() {
        Assert.Equal(ExcelHtmlExportProfile.SemanticTables,
            new ExcelHtmlExportOptions().ExportProfile);
        Assert.Equal(ExcelHtmlExportProfile.VisualReview,
            new ExcelHtmlExportOptions { ExportProfile = ExcelHtmlExportProfile.VisualReview, Style = OfficeVisualThemeKind.Report }.ExportProfile);
        Assert.Equal(PowerPointHtmlExportProfile.SemanticSlides,
            new PowerPointHtmlExportOptions().ExportProfile);
        Assert.Equal(PowerPointHtmlExportProfile.VisualReview,
            new PowerPointHtmlExportOptions { ExportProfile = PowerPointHtmlExportProfile.VisualReview, Style = OfficeVisualThemeKind.Report }.ExportProfile);
        Assert.Equal(WordHtmlExportProfile.PrintReview,
            WordHtmlExportOptions.CreatePrintReviewProfile().ExportProfile);
        Assert.Equal(RtfHtmlExportProfile.PrintReview,
            new RtfHtmlExportOptions { ExportProfile = RtfHtmlExportProfile.PrintReview }.ExportProfile);
        Assert.Equal(HtmlConversionProfile.Semantic,
            new ExcelHtmlExportOptions().SharedProfile);
        Assert.Equal(HtmlConversionProfile.PositionedReview,
            new PowerPointHtmlExportOptions { ExportProfile = PowerPointHtmlExportProfile.VisualReview, Style = OfficeVisualThemeKind.Report }.SharedProfile);
        Assert.Equal(HtmlConversionProfile.Document,
            WordHtmlExportOptions.CreateDocumentRoundTripProfile().SharedProfile);
        Assert.Equal(HtmlConversionProfile.HighFidelityPrint,
            new RtfHtmlExportOptions { ExportProfile = RtfHtmlExportProfile.PrintReview }.SharedProfile);

        Assert.Throws<ArgumentOutOfRangeException>(() =>
            new ExcelHtmlExportOptions().Profile = OfficeHtmlConversionProfile.WordPrintReview);
        Assert.Throws<ArgumentOutOfRangeException>(() =>
            new PowerPointHtmlExportOptions().Profile = OfficeHtmlConversionProfile.ExcelVisualReview);
        Assert.Throws<ArgumentOutOfRangeException>(() =>
            new WordHtmlExportOptions().Profile = OfficeHtmlConversionProfile.PowerPointVisualReview);
        Assert.Throws<ArgumentOutOfRangeException>(() =>
            new RtfHtmlExportOptions().Profile = OfficeHtmlConversionProfile.WordSemanticDocument);
    }

    [Fact]
    public void TargetCapabilityContracts_KeepDirectionalProfilesSeparate() {
        HtmlTargetCapabilityContract word = HtmlTargetCapabilityContracts.Get(HtmlConversionTarget.Word);
        HtmlTargetCapabilityContract pdf = HtmlTargetCapabilityContracts.Get(HtmlConversionTarget.Pdf);
        HtmlTargetCapabilityContract image = HtmlTargetCapabilityContracts.Get(HtmlConversionTarget.Image);

        Assert.Equal(new[] { "OfficeIMO", "UntrustedHtml", "TrustedDocument" }, word.HtmlToTarget.Profiles);
        Assert.Equal(new[] { "SemanticDocument", "DocumentRoundTrip", "PrintReview" }, word.TargetToHtml!.Profiles);
        Assert.Equal(new[] { "PagedPrint" }, pdf.HtmlToTarget.Profiles);
        Assert.Equal(new[] { "Semantic", "PositionedReview" }, pdf.TargetToHtml!.Profiles);
        Assert.Null(image.TargetToHtml);
        Assert.DoesNotContain("PositionedReview", pdf.HtmlToTarget.Profiles);
        Assert.DoesNotContain("PagedPrint", pdf.TargetToHtml.Profiles);
        HtmlToTargetCapabilityContract pdfImport = pdf.HtmlToTarget;
        TargetToHtmlCapabilityContract pdfExport = pdf.TargetToHtml;
        Assert.Equal(HtmlCapabilitySupportLevel.Approximated, pdfImport.GetSupport(HtmlSemanticFeature.Forms));
        Assert.Equal(HtmlCapabilitySupportLevel.Supported, pdfExport.GetSupport(HtmlSemanticFeature.Forms));
        Assert.NotEqual(pdfImport.EntryPoint, pdfExport.EntryPoint);
        Assert.NotEqual(pdfImport.ResultContract, pdfExport.ResultContract);
        Assert.NotEqual(pdfImport.IoAndAsyncBoundary, pdfExport.IoAndAsyncBoundary);
        Assert.NotEqual(pdfImport.DiagnosticsContract, pdfExport.DiagnosticsContract);
    }

    [Fact]
    public void DirectionalCapabilityAndCatalogCollections_AreDefensiveSnapshots() {
        string[] profiles = { "One" };
        HtmlSemanticFeature[] supported = Enum.GetValues(typeof(HtmlSemanticFeature)).Cast<HtmlSemanticFeature>().ToArray();
        var route = new HtmlToTargetCapabilityContract(
            "Convert", "Result", "Sync", "Structured diagnostics", profiles,
            supported, Array.Empty<HtmlSemanticFeature>(), Array.Empty<HtmlSemanticFeature>());

        profiles[0] = "Mutated";
        supported[0] = supported[1];

        Assert.Equal("One", route.Profiles[0]);
        Assert.Equal(HtmlCapabilitySupportLevel.Supported, route.GetSupport(HtmlSemanticFeature.Metadata));
        Assert.Throws<NotSupportedException>(() => ((IList<string>)route.Profiles)[0] = "Changed");
        Assert.Throws<NotSupportedException>(() =>
            ((IList<HtmlTargetCapabilityContract>)HtmlTargetCapabilityContracts.All).RemoveAt(0));

        var artifactSource = new List<HtmlCapabilityGalleryArtifact> {
            new HtmlCapabilityGalleryArtifact("source", "html", "source.html", "text/html", 1, new string('0', 64))
        };
        var diagnosticSource = new List<HtmlDiagnostic> {
            new HtmlDiagnostic("OfficeIMO.Tests", "Snapshot", "snapshot")
        };
        var gallery = new HtmlCapabilityGalleryResult(
            new HtmlCapabilityGalleryScenario("snapshot", "Snapshot", "HTML", "Snapshot proof"),
            artifactSource,
            diagnosticSource);
        artifactSource.Clear();
        diagnosticSource.Clear();

        Assert.Single(gallery.Artifacts);
        Assert.Single(gallery.Diagnostics);
        Assert.True(gallery.IsReadOnly);
        Assert.True(gallery.Diagnostics.IsReadOnly);
        Assert.Throws<NotSupportedException>(() => ((IList<HtmlCapabilityGalleryArtifact>)gallery.Artifacts).Clear());
        Assert.Throws<InvalidOperationException>(() => gallery.AddArtifact(
            new HtmlCapabilityGalleryArtifact("late", "html", "late.html", "text/html", 1, new string('1', 64))));
        Assert.Throws<InvalidOperationException>(() => gallery.Diagnostics.Clear());
        Assert.Throws<InvalidOperationException>(() => gallery.Diagnostics.Add(
            new HtmlDiagnostic("OfficeIMO.Tests", "Late", "late")));

        var builder = new HtmlCapabilityGalleryResult(
            new HtmlCapabilityGalleryScenario("builder", "Builder", "HTML", "Compatibility builder"));
        builder.AddArtifact(new HtmlCapabilityGalleryArtifact(
            "initial", "html", "initial.html", "text/html", 1, new string('2', 64)));
        builder.Diagnostics.Add(new HtmlDiagnostic("OfficeIMO.Tests", "Initial", "initial"));
        var manifest = new HtmlCapabilityGalleryManifest(
            builder,
            HtmlConversionProfile.Document,
            roundTripScore: null,
            resourceManifest: null);

        builder.AddArtifact(new HtmlCapabilityGalleryArtifact(
            "later", "html", "later.html", "text/html", 1, new string('3', 64)));
        builder.Diagnostics.Add(new HtmlDiagnostic("OfficeIMO.Tests", "Later", "later"));

        Assert.Single(manifest.Result.Artifacts);
        Assert.Single(manifest.Result.Diagnostics);
        Assert.True(manifest.Result.IsReadOnly);
        Assert.True(manifest.Result.Diagnostics.IsReadOnly);
    }

    [Fact]
    public void DocumentOutputSettings_ComposeShellPolicyAndKeepCompatibilityAliasesSynchronized() {
        var excel = new ExcelHtmlExportOptions { ExportProfile = ExcelHtmlExportProfile.VisualReview, Style = OfficeVisualThemeKind.Report };
        excel.DocumentOutput.EmitDocumentShell = false;
        excel.DocumentOutput.Language = "pl-PL";
        excel.DocumentOutput.NewLine = "\r\n";
        excel.Title = "Review";

        Assert.False(excel.EmitDocumentShell);
        Assert.Equal("pl-PL", excel.Language);
        Assert.Equal("\r\n", excel.NewLine);
        Assert.Equal("Review", excel.DocumentOutput.Title);
        Assert.True(excel.IncludeDefaultStyles);
        Assert.Equal(OfficeVisualThemeKind.Report, excel.Theme);

        var rtf = new RtfHtmlExportOptions();
        Assert.True(rtf.FragmentOnly);
        rtf.FragmentOnly = false;
        Assert.True(rtf.DocumentOutput.EmitDocumentShell);

        OfficeHtmlDocumentOptions clone = excel.DocumentOutput.Clone();
        clone.Title = "Clone";
        Assert.Equal("Review", excel.Title);
    }

    [Fact]
    public void DocumentOutputSettings_DriveRealWordAndExcelDocumentAndFragmentOutput() {
        using WordDocument word = WordDocument.Create();
        word.AddParagraph("Fragment body");
        WordHtmlExportOptions wordOptions = new WordHtmlExportOptions();
        wordOptions.EmitDocumentShell = false;
        wordOptions.AdditionalMetaTags.Add(("review-id", "discarded-in-fragment"));

        HtmlTextConversionResult wordResult = word.ConvertToHtmlWithEvidence(wordOptions);

        Assert.StartsWith("<style", wordResult.RequireValue(), StringComparison.OrdinalIgnoreCase);
        Assert.Contains("Fragment body", wordResult.Value, StringComparison.Ordinal);
        Assert.DoesNotContain("<html", wordResult.Value, StringComparison.OrdinalIgnoreCase);
        Assert.DoesNotContain("review-id", wordResult.Value, StringComparison.Ordinal);
        Assert.Contains(wordResult.Report.Diagnostics, diagnostic =>
            diagnostic.Code == "document-head-metadata-omitted-for-fragment");

        using ExcelDocument workbook = ExcelDocument.Create(new MemoryStream());
        workbook.AddSheet("Data").Cell(1, 1).Value("Value");
        ExcelHtmlExportOptions excelOptions = new ExcelHtmlExportOptions();
        excelOptions.Title = "Packed review";
        excelOptions.Language = "pl-PL";
        excelOptions.NewLine = "\r\n";

        string documentHtml = workbook.ToHtml(excelOptions);
        Assert.StartsWith("<!doctype html>\r\n<html lang=\"pl-PL\">", documentHtml, StringComparison.Ordinal);
        Assert.Contains("<title>Packed review</title>", documentHtml, StringComparison.Ordinal);

        excelOptions.EmitDocumentShell = false;
        string fragmentHtml = workbook.ToHtml(excelOptions);
        Assert.DoesNotContain("<!doctype", fragmentHtml, StringComparison.OrdinalIgnoreCase);
        Assert.DoesNotContain("<html", fragmentHtml, StringComparison.OrdinalIgnoreCase);
        Assert.Contains("<table", fragmentHtml, StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public void DocumentOutputSettings_PreserveRequiredAndCallerBodyClassesAcrossAdapters() {
        using WordDocument word = WordDocument.Create();
        word.AddParagraph("Word");
        WordHtmlExportOptions wordOptions = new WordHtmlExportOptions();
        wordOptions.DocumentOutput.BodyClass = "customer-shell officeimo-html customer-shell";
        Assert.Contains("class=\"officeimo-html officeimo-word-html customer-shell\"", word.ToHtml(wordOptions), StringComparison.Ordinal);

        using ExcelDocument workbook = ExcelDocument.Create(new MemoryStream());
        workbook.AddSheet("Data").Cell(1, 1).Value("Excel");
        ExcelHtmlExportOptions excelOptions = new ExcelHtmlExportOptions();
        excelOptions.DocumentOutput.BodyClass = "customer-shell";
        Assert.Contains("<body class=\"officeimo-html officeimo-excel-html customer-shell\"", workbook.ToHtml(excelOptions), StringComparison.Ordinal);

        string presentationPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".pptx");
        try {
            using PowerPointDocument presentation = PowerPointDocument.Create(presentationPath);
            presentation.AddSlide().AddTextBox("PowerPoint");
            PowerPointHtmlExportOptions powerPointOptions = new PowerPointHtmlExportOptions();
            powerPointOptions.DocumentOutput.BodyClass = "customer-shell";
            Assert.Contains("<body class=\"officeimo-html officeimo-powerpoint-html customer-shell\"", presentation.ToHtml(powerPointOptions), StringComparison.Ordinal);
        } finally {
            if (File.Exists(presentationPath)) File.Delete(presentationPath);
        }

        RtfDocument rtf = RtfDocument.Create();
        rtf.AddParagraph("RTF");
        RtfHtmlExportOptions rtfOptions = new RtfHtmlExportOptions { ExportProfile = RtfHtmlExportProfile.PrintReview };
        rtfOptions.DocumentOutput.BodyClass = "customer-shell";
        Assert.Contains("<body class=\"officeimo-html officeimo-rtf-html customer-shell\"", rtf.ToHtml(rtfOptions), StringComparison.Ordinal);

    }

    [Fact]
    public void WordFieldReviewPolicy_PreservesStoredResultAndMakesInstructionsInertOptInMetadata() {
        using WordDocument document = WordDocument.Create();
        document.Properties.Creator = "Stored Author";
        document.AddParagraph("Author: ").AddField(WordFieldType.Author);

        HtmlTextConversionResult visible = document.ConvertToHtmlWithEvidence(new WordHtmlExportOptions {
            FieldPolicy = WordFieldExportPolicy.VisibleResult
        });
        HtmlTextConversionResult review = document.ConvertToHtmlWithEvidence(new WordHtmlExportOptions {
            FieldPolicy = WordFieldExportPolicy.VisibleResultWithReviewMetadata
        });

        Assert.DoesNotContain("data-officeimo-field-instruction", visible.Value, StringComparison.Ordinal);
        Assert.Contains("data-officeimo-field-instruction", review.Value, StringComparison.Ordinal);
        Assert.Contains("AUTHOR", review.Value, StringComparison.OrdinalIgnoreCase);
        Assert.Contains("never evaluates Word fields", review.Value, StringComparison.Ordinal);
        Assert.DoesNotContain("<script", review.Value, StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public void WordHtmlReview_ExportsFloatingPictureGeometryAndEffectsAsDiagnosedInertMetadata() {
        using WordDocument document = WordDocument.Create();
        byte[] pixels = Convert.FromBase64String(
            "iVBORw0KGgoAAAANSUhEUgAAABgAAAAYCAYAAADgdz34AAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAAJcEhZcwAADsMAAA7DAcdvqGQAAABFSURBVEhLY1BNfv2flpgBXYDaeBhaILCzkSKMbt6oBRgY3bxRCzAwunmjFmBgdPNGLcDA6OaNWoCB0c3DsIDaeNQCghgAFxBXzP1LTe4AAAAASUVORK5CYII=");
        using var imageStream = new MemoryStream(pixels);
        WordParagraph paragraph = document.AddParagraph();
        paragraph.AddImage(imageStream, "floating.png", OfficeIMO.OfficeLength.Pixels(48), OfficeIMO.OfficeLength.Pixels(36), options: new OfficeIMO.Word.WordImageOptions { Wrapping = WordImageTextWrapping.Square, AltText = "Floating marker" });
        WordImage image = Assert.IsType<WordImage>(paragraph.Image);
        image.HorizontalPositionRelativeFrom = WordHorizontalRelativePosition.Page;
        image.VerticalPositionRelativeFrom = WordVerticalRelativePosition.Page;
        image.HorizontalPositionOffset = OfficeIMO.OfficeLength.Emus(914400);
        image.VerticalPositionOffset = OfficeIMO.OfficeLength.Emus(457200);
        image.Rotation = 15;
        image.LuminanceBrightness = 20;

        HtmlTextConversionResult result = document.ConvertToHtmlWithEvidence(WordHtmlExportOptions.CreatePrintReviewProfile());

        Assert.Contains("data-officeimo-anchor=\"floating\"", result.Value, StringComparison.Ordinal);
        Assert.Contains("data-officeimo-wrap=\"Square\"", result.Value, StringComparison.Ordinal);
        Assert.Contains("data-officeimo-horizontal-offset-emu=\"914400\"", result.Value, StringComparison.Ordinal);
        Assert.Contains("data-officeimo-vertical-offset-emu=\"457200\"", result.Value, StringComparison.Ordinal);
        Assert.Contains("data-officeimo-rotation=\"15\"", result.Value, StringComparison.Ordinal);
        Assert.Contains("data-officeimo-brightness=\"20\"", result.Value, StringComparison.Ordinal);
        Assert.Contains(result.Report.Diagnostics, diagnostic =>
            diagnostic.Code == "floating-image-projected-for-review" &&
            diagnostic.LossKind == OfficeConversionLossKind.Approximation);
    }

    [Fact]
    public void WordHtmlReview_ProjectsTrackedChangesAcrossStoriesWithoutMutatingSource() {
        using WordDocument document = WordDocument.Create();
        document.AddParagraph("Body ").AddInsertedText("new", "Reviewer").AddDeletedText("old", "Reviewer");
        document.Sections[0].PageSetup.Header
            .AddParagraph("Header ").AddInsertedText("new", "Reviewer").AddDeletedText("old", "Reviewer");
        string bodyXml = ReviewPackageXml(document, package => package.MainDocumentPart!.Document!);
        string headerXml = ReviewPackageXml(document, package => package.MainDocumentPart!.HeaderParts.Single().Header!);

        string finalHtml = document.ToHtml(new WordHtmlExportOptions {
            ExportHeadersAndFooters = true,
            TrackedChangePolicy = WordTrackedChangeExportPolicy.Final
        });
        string originalHtml = document.ToHtml(new WordHtmlExportOptions {
            ExportHeadersAndFooters = true,
            TrackedChangePolicy = WordTrackedChangeExportPolicy.Original
        });
        string markupHtml = document.ToHtml(WordHtmlExportOptions.CreateDocumentRoundTripProfile());

        Assert.Contains("Body new", finalHtml, StringComparison.Ordinal);
        Assert.Contains("Header new", finalHtml, StringComparison.Ordinal);
        Assert.DoesNotContain("Body old", finalHtml, StringComparison.Ordinal);
        Assert.Contains("Body old", originalHtml, StringComparison.Ordinal);
        Assert.Contains("Header old", originalHtml, StringComparison.Ordinal);
        Assert.DoesNotContain("Body new", originalHtml, StringComparison.Ordinal);
        Assert.Contains("<ins", markupHtml, StringComparison.OrdinalIgnoreCase);
        Assert.Contains("<del", markupHtml, StringComparison.OrdinalIgnoreCase);
        Assert.Contains("data-officeimo-review-policy=\"markup\"", markupHtml, StringComparison.Ordinal);
        Assert.Equal(bodyXml, ReviewPackageXml(document, package => package.MainDocumentPart!.Document!));
        Assert.Equal(headerXml, ReviewPackageXml(document, package => package.MainDocumentPart!.HeaderParts.Single().Header!));
    }

    [Fact]
    public void WordHtmlReview_ScopesInventoriesToEnabledStoriesAndSelectedTrackedView() {
        using WordDocument document = WordDocument.Create();
        WordParagraph body = document.AddParagraph("Body field: ");
        body.AddField(WordFieldType.Author);
        body.AddInsertedText("body revision", "Reviewer");
        WordParagraph header = document.Sections[0]
            .PageSetup.Header
            .AddParagraph("PRIVATE HEADER ");
        header.Edit(xml => xml.Append(new SimpleField(new Run(new Text("PRIVATE HEADER RESULT"))) {
            Instruction = "PRIVATE_HEADER_FIELD"
        }));
        header.AddInsertedText("PRIVATE HEADER REVISION", "Reviewer");

        var deletedField = new DeletedRun {
            Author = "Reviewer",
            Date = DateTime.UtcNow,
            Id = "9001"
        };
        deletedField.Append(
            new Run(new FieldChar { FieldCharType = FieldCharValues.Begin }),
            new Run(new FieldCode(" PRIVATE_DELETED_FIELD ")),
            new Run(new FieldChar { FieldCharType = FieldCharValues.Separate }),
            new Run(new DeletedText("PRIVATE DELETED RESULT")),
            new Run(new FieldChar { FieldCharType = FieldCharValues.End }));
        body.Edit(xml => xml.Append(deletedField));

        HtmlTextConversionResult result = document.ConvertToHtmlWithEvidence(new WordHtmlExportOptions {
            ExportHeadersAndFooters = false,
            TrackedChangePolicy = WordTrackedChangeExportPolicy.Markup,
            FieldPolicy = WordFieldExportPolicy.VisibleResultWithReviewMetadata
        });
        HtmlTextConversionResult finalResult = document.ConvertToHtmlWithEvidence(new WordHtmlExportOptions {
            ExportHeadersAndFooters = false,
            TrackedChangePolicy = WordTrackedChangeExportPolicy.Final,
            FieldPolicy = WordFieldExportPolicy.VisibleResultWithReviewMetadata
        });

        Assert.Contains("body revision", result.Value, StringComparison.Ordinal);
        Assert.Contains("data-officeimo-field-location=\"Body\"", result.Value, StringComparison.Ordinal);
        Assert.DoesNotContain("PRIVATE HEADER", result.Value, StringComparison.Ordinal);
        Assert.DoesNotContain("PRIVATE_DELETED_FIELD", finalResult.Value, StringComparison.Ordinal);
        Assert.DoesNotContain("PRIVATE DELETED RESULT", finalResult.Value, StringComparison.Ordinal);
    }

    [Fact]
    public void WordHtmlReview_DetectsFieldsInEnabledFootnotesAndEndnotes() {
        using WordDocument document = WordDocument.Create();
        document.AddParagraph("Footnote").AddFootNote("footnote value");
        document.AddParagraph("Endnote").AddEndNote("endnote value");
        Assert.NotNull(document.FootNotes[0].Paragraphs);
        Assert.NotNull(document.EndNotes[0].Paragraphs);
        document.FootNotes[0].Paragraphs!.Last().AddField(WordFieldType.Page);
        document.EndNotes[0].Paragraphs!.Last().AddField(WordFieldType.NumPages);

        HtmlTextConversionResult result = document.ConvertToHtmlWithEvidence(new WordHtmlExportOptions {
            ExportFootnotes = true,
            ExportEndnotes = true,
            FieldPolicy = WordFieldExportPolicy.VisibleResultWithReviewMetadata
        });

        Assert.Contains("data-officeimo-field-location=\"Footnote\"", result.Value, StringComparison.Ordinal);
        Assert.Contains("data-officeimo-field-location=\"Endnote\"", result.Value, StringComparison.Ordinal);
        Assert.Contains(result.Report.Diagnostics, diagnostic => diagnostic.Code == "field-instructions-flattened");
    }

    [Fact]
    public void WordHtmlReview_BudgetsFieldAndRevisionInventoriesAndRestoresSourceOnFailure() {
        using WordDocument fieldDocument = WordDocument.Create();
        fieldDocument.AddParagraph().Edit(xml => xml.Append(new SimpleField(new Run(new Text("value"))) {
            Instruction = new string('F', 12_000)
        }));
        HtmlConversionLimitException fieldException = Assert.Throws<HtmlConversionLimitException>(() =>
            fieldDocument.ConvertToHtmlWithEvidence(new WordHtmlExportOptions {
                IncludeDefaultCss = false,
                FieldPolicy = WordFieldExportPolicy.VisibleResultWithReviewMetadata,
                MaxOutputCharacters = 8_000
            }));
        Assert.Equal("FieldInventory:instruction", fieldException.LimitSource);

        using WordDocument revisionDocument = WordDocument.Create();
        revisionDocument.AddParagraph().AddInsertedText(new string('R', 6_000), "Reviewer");
        string sourceXml = ReviewPackageXml(revisionDocument, package => package.MainDocumentPart!.Document!);
        HtmlConversionLimitException revisionException = Assert.Throws<HtmlConversionLimitException>(() =>
            revisionDocument.ConvertToHtmlWithEvidence(new WordHtmlExportOptions {
                IncludeDefaultCss = false,
                TrackedChangePolicy = WordTrackedChangeExportPolicy.Markup,
                MaxOutputCharacters = 9_000
            }));
        Assert.Equal("RevisionInventory:text", revisionException.LimitSource);
        Assert.Equal(sourceXml, ReviewPackageXml(revisionDocument, package => package.MainDocumentPart!.Document!));
    }

    [Fact]
    public void PdfHtmlProfileContracts_ExposeDefensiveReadOnlySnapshots() {
        PdfHtmlProfileContract semantic = PdfHtmlProfileContracts.Get(PdfHtmlProfile.Semantic);
        var values = Assert.IsAssignableFrom<IList<string>>(semantic.PreservedSignals);

        Assert.Throws<NotSupportedException>(() => values[0] = "mutated");
        Assert.Equal("metadata", PdfHtmlProfileContracts.Get(PdfHtmlProfile.Semantic).PreservedSignals[0]);
    }

    [Fact]
    public void ExcelHtmlReview_ExposesPivotDefinitionWithoutExecutingInteractiveBehavior() {
        string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xlsx");
        try {
            using ExcelDocument document = ExcelDocument.Create(path);
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Cell(1, 1).Value("Region");
            sheet.Cell(1, 2).Value("Sales");
            sheet.Cell(2, 1).Value("East");
            sheet.Cell(2, 2).Value(10);
            sheet.Cell(3, 1).Value("West");
            sheet.Cell(3, 2).Value(12);
            sheet.AddPivotTable("A1:B3", "D2", options: new ExcelPivotTableOptions {
                Name = "SalesPivot",
                RowFields = new[] { "Region" },
                DataFields = new[] { new ExcelPivotDataField("Sales", ExcelPivotDataFunction.Sum, "Total Sales") }
            });

            HtmlTextConversionResult result = document.ConvertToHtmlWithEvidence(new ExcelHtmlExportOptions());
            string html = result.Value;

            Assert.Contains("data-officeimo-feature=\"pivot-table\"", html, StringComparison.Ordinal);
            Assert.Contains("SalesPivot", html, StringComparison.Ordinal);
            Assert.Contains("Total Sales", html, StringComparison.Ordinal);
            Assert.Contains("refresh, drill, caches, slicers, and timelines remain native workbook behavior", html, StringComparison.Ordinal);
            Assert.Contains(result.Report.Diagnostics, diagnostic =>
                diagnostic.Code == HtmlConversionDiagnosticCodes.ExcelPivotReviewApproximated &&
                diagnostic.LossKind == OfficeConversionLossKind.Approximation);
            Assert.True(result.HasLoss);
            Assert.Throws<HtmlConversionException>(() => result.Report.ThrowIfLoss());
        } finally {
            if (File.Exists(path)) File.Delete(path);
        }
    }

    [Fact]
    public void PowerPointHtmlReview_ExposesMastersSmartArtMediaPosterAndStaticPolicy() {
        string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".pptx");
        try {
            using PowerPointDocument presentation = PowerPointDocument.Create(path);
            PowerPointSlide slide = presentation.AddSlide();
            slide.AddSmartArt(PowerPointSmartArtType.BasicProcess, new[] { "Discover", "Convert", "Review" });
            PowerPointMedia media = slide.AddLinkedVideo(new Uri("https://example.test/review-video.mp4"));
            media.LuminanceBrightness = 15;

            string html = presentation.ToHtml(new PowerPointHtmlExportOptions(), out OfficeConversionReport report);

            Assert.Contains("data-officeimo-feature=\"slide-master\"", html, StringComparison.Ordinal);
            Assert.Contains("data-officeimo-feature=\"smartart\"", html, StringComparison.Ordinal);
            Assert.Contains("Discover", html, StringComparison.Ordinal);
            Assert.Contains("data-officeimo-feature=\"media\"", html, StringComparison.Ordinal);
            Assert.Contains("data-officeimo-poster-frame=\"true\"", html, StringComparison.Ordinal);
            Assert.Contains("Audio and video are never executed", html, StringComparison.Ordinal);
            Assert.DoesNotContain("<script", html, StringComparison.OrdinalIgnoreCase);
            Assert.Contains(report.Diagnostics, diagnostic =>
                diagnostic.Code == HtmlConversionDiagnosticCodes.PowerPointMasterReviewApproximated);
            Assert.Contains(report.Diagnostics, diagnostic =>
                diagnostic.Code == HtmlConversionDiagnosticCodes.PowerPointSmartArtReviewApproximated);
            Assert.Contains(report.Diagnostics, diagnostic =>
                diagnostic.Code == HtmlConversionDiagnosticCodes.PowerPointMediaReviewApproximated);
            Assert.Contains(report.Diagnostics, diagnostic =>
                diagnostic.Code == HtmlConversionDiagnosticCodes.PowerPointEffectReviewApproximated);
            Assert.True(report.HasLoss);
            Assert.Throws<OfficeConversionException>(() => report.ThrowIfLoss());
        } finally {
            if (File.Exists(path)) File.Delete(path);
        }
    }

    /// <summary>Markup read from a copy of the Word package, so reading leaves the document as it is.</summary>
    private static string ReviewPackageXml(WordDocument document, Func<DocumentFormat.OpenXml.Packaging.WordprocessingDocument, DocumentFormat.OpenXml.OpenXmlElement> select) {
        using var package = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(new MemoryStream(document.CurrentPackageBytes()), false);
        return select(package).OuterXml;
    }
}
