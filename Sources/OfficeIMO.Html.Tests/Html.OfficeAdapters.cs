using DocumentFormat.OpenXml.Packaging;
using P = DocumentFormat.OpenXml.Presentation;
using OfficeIMO.Excel;
using OfficeIMO.Excel.Html;
using OfficeIMO.Html;
using OfficeIMO.Drawing;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.Html;
using System.Text.Json;
using Xunit;

namespace OfficeIMO.Tests;

public partial class HtmlOfficeAdapters {
    private static readonly byte[] OnePixelPng = Convert.FromBase64String(
        "iVBORw0KGgoAAAANSUhEUgAAABgAAAAYCAYAAADgdz34AAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAAJcEhZcwAADsMAAA7DAcdvqGQAAABFSURBVEhLY1BNfv2flpgBXYDaeBhaILCzkSKMbt6oBRgY3bxRCzAwunmjFmBgdPNGLcDA6OaNWoCB0c3DsIDaeNQCghgAFxBXzP1LTe4AAAAASUVORK5CYII=");

    [Fact]
    public void ExcelHtml_ExportsSemanticWorksheetRichContent() {
        using ExcelDocument workbook = ExcelDocument.Create(new MemoryStream());
        ExcelSheet sheet = workbook.AddSheet("Sales");
        sheet.Cell(1, 1).Value("Region");
        sheet.Cell(1, 2).Value("Amount");
        sheet.Cell(2, 1).Value("North");
        sheet.Cell(2, 2).Value(123.45);
        sheet.Cell(3, 1).Value("South");
        sheet.Cell(3, 2).Value(98.20);
        sheet.Cell(4, 1).Value("West");
        sheet.Cell(4, 2).Value(140.00);
        sheet.Cell(5, 2).Formula("SUM(B2:B4)");
        sheet.AddComment(2, 2, "Reviewed with finance", "OfficeIMO");
        sheet.AddChart(OfficeChartType.ColumnClustered, "A1:B4", new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 5, Width = OfficeLength.Pixels(280), Height = OfficeLength.Pixels(180), Title = "Revenue Trend" });
        sheet.AddImage(7, 1, OnePixelPng, new OfficeIMO.Excel.ExcelImageOptions {
            Width = OfficeIMO.OfficeLength.Pixels(48),
            Height = OfficeIMO.OfficeLength.Pixels(48),
            OffsetX = OfficeIMO.OfficeLength.Pixels(9),
            OffsetY = OfficeIMO.OfficeLength.Pixels(11),
            Name = "Status Logo",
            AltText = "Inline status marker"
        });

        string html = workbook.ToHtml(new ExcelHtmlExportOptions {
            ExportProfile = ExcelHtmlExportProfile.SemanticTables,
            Style = OfficeHtmlStyle.Report,
            DocumentOutput = { DefaultStyles = OfficeHtmlStyleDelivery.Inline },
            HeaderMode = ExcelHtmlHeaderMode.FirstRow
        });

        Assert.Contains("data-officeimo-profile=\"ExcelSemanticTables\"", html, StringComparison.Ordinal);
        Assert.Contains(">Region</th>", html, StringComparison.Ordinal);
        Assert.Contains(">North</td>", html, StringComparison.Ordinal);
        Assert.Contains("123.45", html, StringComparison.Ordinal);
        Assert.Contains("data-officeimo-value-kind=\"number\" data-officeimo-value=\"123.45\"", html, StringComparison.Ordinal);
        Assert.Contains("--officeimo-accent", html, StringComparison.Ordinal);
        // The formula travels with its cell; the formula inventory is opt-in.
        Assert.DoesNotContain("officeimo-formulas", html, StringComparison.Ordinal);
        Assert.Contains("data-officeimo-value-kind=\"formula\"", html, StringComparison.Ordinal);
        Assert.Contains("SUM(B2:B4)", html, StringComparison.Ordinal);
        Assert.Contains("<figure class=\"officeimo-chart\"", html, StringComparison.Ordinal);
        Assert.Contains("Reviewed with finance", html, StringComparison.Ordinal);
        Assert.Contains("Revenue Trend", html, StringComparison.Ordinal);
        Assert.Contains("officeimo-chart-data", html, StringComparison.Ordinal);
        Assert.Contains(">South</th>", html, StringComparison.Ordinal);
        Assert.Contains(">Amount</th>", html, StringComparison.Ordinal);
        Assert.Contains("Inline status marker", html, StringComparison.Ordinal);
        Assert.DoesNotContain("Offset: 9, 11", html, StringComparison.Ordinal);
        Assert.Contains("data:image/png;base64", html, StringComparison.Ordinal);

        string diagnosticHtml = workbook.ToHtml(new ExcelHtmlExportOptions {
            ExportProfile = ExcelHtmlExportProfile.SemanticTables,
            IncludeFormulaInventory = true,
            IncludeObjectMetadata = true
        });
        Assert.Contains("officeimo-formulas", diagnosticHtml, StringComparison.Ordinal);
        Assert.Contains("Offset: 9, 11", diagnosticHtml, StringComparison.Ordinal);
        Assert.Contains("Type: ColumnClustered", diagnosticHtml, StringComparison.Ordinal);
    }

    [Fact]
    public void ExcelHtml_ExportsVisualReviewFromSharedSvgRenderer() {
        using ExcelDocument workbook = ExcelDocument.Create(new MemoryStream());
        ExcelSheet sheet = workbook.AddSheet("Visual");
        sheet.Cell(1, 1).Value("Metric");
        sheet.Cell(1, 2).Value("Score");
        sheet.Cell(2, 1).Value("Ready");
        sheet.Cell(2, 2).Value(12);
        sheet.Cell(3, 1).Value("Done");
        sheet.Cell(3, 2).Value(18);
        sheet.AddComment(2, 2, "Visual comment proof", "OfficeIMO");
        sheet.AddChart(OfficeChartType.ColumnClustered, "A1:B3", new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 4, Width = OfficeLength.Pixels(240), Height = OfficeLength.Pixels(150), Title = "Visual Chart" });
        sheet.AddImage(3, 3, OnePixelPng, new OfficeIMO.Excel.ExcelImageOptions {
            Width = OfficeIMO.OfficeLength.Pixels(36),
            Height = OfficeIMO.OfficeLength.Pixels(36),
            Name = "Visual Logo",
            AltText = "Visual image marker"
        });

        string html = workbook.ToHtml(new ExcelHtmlExportOptions {
            ExportProfile = ExcelHtmlExportProfile.VisualReview
        });

        Assert.Contains("data-officeimo-profile=\"ExcelVisualReview\"", html, StringComparison.Ordinal);
        Assert.Contains("data-officeimo-visual-owner=\"OfficeIMO.Core\"", html, StringComparison.Ordinal);
        Assert.Contains("<svg", html, StringComparison.OrdinalIgnoreCase);
        Assert.Contains("Ready", html, StringComparison.Ordinal);
        Assert.Contains("Visual Chart", html, StringComparison.Ordinal);
        Assert.Contains("data-officeimo-visual-proof=\"comment-callout\"", html, StringComparison.Ordinal);
        Assert.Contains("Visual comment proof", html, StringComparison.Ordinal);
        Assert.Contains("dependency-free callout approximation", html, StringComparison.Ordinal);
    }

    [Fact]
    public void ExcelHtml_VisualWorkbookNamespacesEmbeddedSvgIdsPerWorksheet() {
        using ExcelDocument workbook = ExcelDocument.Create(new MemoryStream());
        ExcelSheet first = workbook.AddSheet("One");
        first.Cell(1, 1).Value("Shared label");
        first.ColumnWidth(1, ExcelColumnWidth.Characters(14));

        ExcelSheet second = workbook.AddSheet("Two");
        second.Cell(1, 1).Value("Shared label");
        second.ColumnWidth(1, ExcelColumnWidth.Characters(14));

        string html = workbook.ToHtml(new ExcelHtmlExportOptions {
            ExportProfile = ExcelHtmlExportProfile.VisualReview
        });

        Assert.Contains("id=\"officeimo-sheet-svg-one-1-xl-text-1-1\"", html, StringComparison.Ordinal);
        Assert.Contains("id=\"officeimo-sheet-svg-two-2-xl-text-1-1\"", html, StringComparison.Ordinal);
        Assert.Contains("clip-path=\"url(#officeimo-sheet-svg-one-1-xl-text-1-1)\"", html, StringComparison.Ordinal);
        Assert.Contains("clip-path=\"url(#officeimo-sheet-svg-two-2-xl-text-1-1)\"", html, StringComparison.Ordinal);
        Assert.DoesNotContain("id=\"xl-text-1-1\"", html, StringComparison.Ordinal);
        Assert.DoesNotContain("url(#xl-text-1-1)", html, StringComparison.Ordinal);
    }

    [Fact]
    public void ExcelHtml_CapabilityGalleryWritesSharedManifestForRichWorkbook() {
        using ExcelDocument workbook = ExcelDocument.Create(new MemoryStream());
        ExcelSheet sheet = workbook.AddSheet("Gallery");
        sheet.Cell(1, 1).Value("Region");
        sheet.Cell(1, 2).Value("Amount");
        sheet.Cell(2, 1).Value("North");
        sheet.Cell(2, 2).Value(42);
        sheet.Cell(3, 1).Value("South");
        sheet.Cell(3, 2).Value(57);
        sheet.Cell(4, 2).Formula("SUM(B2:B3)");
        sheet.AddComment(2, 2, "Gallery comment", "OfficeIMO");
        sheet.AddChart(OfficeChartType.ColumnClustered, "A1:B3", new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 4, Width = OfficeLength.Pixels(240), Height = OfficeLength.Pixels(150), Title = "Gallery Chart" });
        sheet.AddImage(6, 1, OnePixelPng, new OfficeIMO.Excel.ExcelImageOptions {
            Width = OfficeIMO.OfficeLength.Pixels(36),
            Height = OfficeIMO.OfficeLength.Pixels(36),
            Name = "Gallery Logo",
            AltText = "Gallery image"
        });

        string directory = Path.Combine(Path.GetTempPath(), "OfficeIMO.HtmlOfficeAdapters", Guid.NewGuid().ToString("N"));
        HtmlCapabilityGalleryManifest manifest = workbook.SaveHtmlCapabilityGallery(directory, new ExcelHtmlCapabilityGalleryOptions {
            ScenarioId = "excel-gallery-rich",
            Title = "Excel Gallery Rich"
        });

        Assert.Equal("excel-gallery-rich", manifest.Result.Scenario.Id);
        Assert.Equal(HtmlConversionProfile.PositionedReview, manifest.Profile);
        Assert.Equal(new[] {
            OfficeHtmlConversionProfile.ExcelSemanticTables,
            OfficeHtmlConversionProfile.ExcelVisualReview
        }, manifest.OfficeProfiles);
        Assert.Equal(2, manifest.Result.Artifacts.Count);
        Assert.Contains(manifest.Expectations, expectation => expectation.Feature == "formulas" && expectation.Outcome == HtmlCapabilityGalleryExpectationOutcome.Preserved);
        Assert.Contains(manifest.Expectations, expectation => expectation.Feature == "comments" && expectation.Outcome == HtmlCapabilityGalleryExpectationOutcome.VisualProof);
        Assert.Contains(manifest.Expectations, expectation => expectation.Feature == "charts" && expectation.Outcome == HtmlCapabilityGalleryExpectationOutcome.Preserved);
        Assert.Contains(manifest.Expectations, expectation => expectation.Feature == "images" && expectation.Outcome == HtmlCapabilityGalleryExpectationOutcome.VisualProof);
        Assert.Contains(manifest.Result.Diagnostics, diagnostic => diagnostic.Code == "ExcelCommentVisualReviewRendered");
        Assert.Contains(manifest.Result.Diagnostics, diagnostic => diagnostic.Code == "ExcelChartSemanticDataPreserved");

        string semanticPath = Path.Combine(directory, "excel-gallery-rich.semantic.html");
        string visualPath = Path.Combine(directory, "excel-gallery-rich.visual.html");
        string manifestJsonPath = Path.Combine(directory, "excel-gallery-rich.manifest.json");
        Assert.True(File.Exists(semanticPath));
        Assert.True(File.Exists(visualPath));
        Assert.True(File.Exists(manifestJsonPath));
        string semanticHtml = File.ReadAllText(semanticPath);
        Assert.Contains("Gallery comment", semanticHtml, StringComparison.Ordinal);
        Assert.Contains("officeimo-chart-data", semanticHtml, StringComparison.Ordinal);
        Assert.Contains(">South</th>", semanticHtml, StringComparison.Ordinal);
        Assert.Contains(">57</td>", semanticHtml, StringComparison.Ordinal);
        string visualHtml = File.ReadAllText(visualPath);
        Assert.Contains("Gallery Chart", visualHtml, StringComparison.Ordinal);
        Assert.Contains("Gallery comment", visualHtml, StringComparison.Ordinal);
        Assert.Contains("data-officeimo-visual-proof=\"comment-callout\"", visualHtml, StringComparison.Ordinal);

        string manifestJson = File.ReadAllText(manifestJsonPath);
        using JsonDocument json = JsonDocument.Parse(manifestJson);
        JsonElement root = json.RootElement;
        Assert.Equal("officeimo.html.capability-gallery", root.GetProperty("schemaId").GetString());
        Assert.Equal("excel-gallery-rich", root.GetProperty("scenario").GetProperty("id").GetString());
        Assert.Equal("PositionedReview", root.GetProperty("profile").GetProperty("id").GetString());
        JsonElement officeProfiles = root.GetProperty("officeProfiles");
        Assert.Equal(2, officeProfiles.GetArrayLength());
        Assert.Equal("ExcelSemanticTables", officeProfiles[0].GetProperty("id").GetString());
        Assert.Equal("ExcelVisualReview", officeProfiles[1].GetProperty("id").GetString());
        Assert.Equal("OfficeIMO.Drawing", officeProfiles[1].GetProperty("visualPrimitiveOwner").GetString());
        Assert.Equal(2, root.GetProperty("artifacts").GetArrayLength());
        Assert.Contains("charts", manifestJson, StringComparison.Ordinal);
        Assert.Contains("visual renderer owner", manifestJson, StringComparison.Ordinal);
        Assert.Contains("ExcelCommentVisualReviewRendered", manifestJson, StringComparison.Ordinal);
        Assert.Contains("ExcelChartSemanticDataPreserved", manifestJson, StringComparison.Ordinal);
    }

    [Fact]
    public void ExcelHtml_LoadsSemanticRichWorkbookBackToNativeWorkbook() {
        using ExcelDocument workbook = ExcelDocument.Create(new MemoryStream());
        ExcelSheet sheet = workbook.AddSheet("Roundtrip");
        sheet.Cell(1, 1).Value("Region");
        sheet.Cell(1, 2).Value("Amount");
        sheet.Cell(2, 1).Value("North");
        sheet.Cell(2, 2).Value(123.45);
        sheet.Cell(3, 1).Value("South");
        sheet.Cell(3, 2).Value(98.20);
        sheet.Cell(4, 1).Value("West");
        sheet.Cell(4, 2).Value(140.00);
        sheet.Cell(5, 2).Formula("SUM(B2:B4)");
        sheet.AddComment(2, 2, "Reviewed with finance", "OfficeIMO");
        sheet.AddChart(OfficeChartType.ColumnClustered, "A1:B4", new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 5, Width = OfficeLength.Pixels(280), Height = OfficeLength.Pixels(180), Title = "Revenue Trend" });
        sheet.AddImage(7, 1, OnePixelPng, new OfficeIMO.Excel.ExcelImageOptions {
            Width = OfficeIMO.OfficeLength.Pixels(48),
            Height = OfficeIMO.OfficeLength.Pixels(48),
            OffsetX = OfficeIMO.OfficeLength.Pixels(9),
            OffsetY = OfficeIMO.OfficeLength.Pixels(11),
            Name = "Status Logo",
            AltText = "Inline status marker"
        });

        string html = workbook.ToHtml(new ExcelHtmlExportOptions {
            ExportProfile = ExcelHtmlExportProfile.SemanticTables,
            Style = OfficeHtmlStyle.Report
        });

        var exportedHtml = new AngleSharp.Html.Parser.HtmlParser().ParseDocument(html);
        var chartFrame = Assert.Single(exportedHtml.QuerySelectorAll("[data-officeimo-layer-kind='chart']"));
        Assert.Equal("1", chartFrame.GetAttribute("data-officeimo-row"));
        Assert.Equal("5", chartFrame.GetAttribute("data-officeimo-column"));
        Assert.Equal("280", chartFrame.GetAttribute("data-officeimo-width"));
        Assert.Equal("180", chartFrame.GetAttribute("data-officeimo-height"));
        HtmlToExcelResult result = OfficeIMO.Html.HtmlConversionDocument.Parse(
            html,
            HtmlLoadOptions.CreateTrustedProfile()).ConvertToExcelWithEvidence();
        using ExcelDocument imported = result.Value;
        ExcelSheet importedSheet = imported.Sheets.Single(importedSheet => importedSheet.Name == "Roundtrip");

        Assert.Equal(1, result.Sheets);
        Assert.True(result.Cells >= 8);
        Assert.Equal(1, result.Formulas);
        Assert.Equal(1, result.Comments);
        Assert.Equal(1, result.Images);
        Assert.Equal(1, result.Charts);
        Assert.Empty(result.Report.Diagnostics);
        Assert.True(importedSheet.TryGetCellText(2, 1, out string region));
        Assert.Equal("North", region);
        Assert.Contains(importedSheet.GetFormulaCells(), formula => formula.CellReference == "B5" && formula.Formula == "SUM(B2:B4)");
        Assert.Contains(importedSheet.GetComments(), comment => comment.CellReference == "B2" && comment.Text == "Reviewed with finance" && comment.Author == "OfficeIMO");
        ExcelImage importedImage = Assert.Single(importedSheet.Images);
        Assert.Equal(9, importedImage.OffsetX.ToPixels());
        Assert.Equal(11, importedImage.OffsetY.ToPixels());
        ExcelChart importedChart = Assert.Single(importedSheet.Charts);
        Assert.True(importedChart.TryGetSnapshot(out ExcelChartInfo snapshot));
        Assert.Equal(1, snapshot.RowIndex);
        Assert.Equal(5, snapshot.ColumnIndex);
        Assert.Equal(280, snapshot.Width.ToPixels());
        Assert.Equal(180, snapshot.Height.ToPixels());
        Assert.Equal(new[] { "North", "South", "West" }, snapshot.Data.Categories);
        OfficeSeries importedSeries = Assert.Single(snapshot.Data.Series);
        Assert.Equal("Amount", importedSeries.Name);
        Assert.Equal(new[] { 123.45D, 98.2D, 140D }, importedSeries.Values);

        string roundTripHtml = imported.ToHtml(new ExcelHtmlExportOptions {
            ExportProfile = ExcelHtmlExportProfile.SemanticTables,
            Style = OfficeHtmlStyle.Report
        });

        Assert.Contains("data-officeimo-profile=\"ExcelSemanticTables\"", roundTripHtml, StringComparison.Ordinal);
        Assert.Contains("North", roundTripHtml, StringComparison.Ordinal);
        Assert.Contains("SUM(B2:B4)", roundTripHtml, StringComparison.Ordinal);
        Assert.Contains("Reviewed with finance", roundTripHtml, StringComparison.Ordinal);
        Assert.Contains("Revenue Trend", roundTripHtml, StringComparison.Ordinal);
        Assert.Contains("officeimo-chart-data", roundTripHtml, StringComparison.Ordinal);
        Assert.Contains(">South</th>", roundTripHtml, StringComparison.Ordinal);
        Assert.Contains(">Amount</th>", roundTripHtml, StringComparison.Ordinal);
        Assert.Contains("Inline status marker", roundTripHtml, StringComparison.Ordinal);
        Assert.Contains("data:image/png;base64", roundTripHtml, StringComparison.Ordinal);
    }

    [Fact]
    public void ExcelHtml_RoundTripsImageTransformsAbsoluteAnchorAndDrawingOrder() {
        using ExcelDocument workbook = ExcelDocument.Create(new MemoryStream());
        ExcelSheet sheet = workbook.AddSheet("Drawings");
        sheet.Cell(1, 1).Value("Category");
        sheet.Cell(1, 2).Value("Value");
        sheet.Cell(2, 1).Value("A");
        sheet.Cell(2, 2).Value(10);
        sheet.Cell(3, 1).Value("B");
        sheet.Cell(3, 2).Value(20);
        sheet.AddChart(OfficeChartType.ColumnClustered, "A1:B3", new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 4, Width = OfficeLength.Pixels(240), Height = OfficeLength.Pixels(140), Title = "Layer base" });
        ExcelImage image = sheet.AddImage(OfficeIMO.OfficeLength.Pixels(33), OfficeIMO.OfficeLength.Pixels(44), OnePixelPng, new OfficeIMO.Excel.ExcelImageOptions {
            Width = OfficeIMO.OfficeLength.Pixels(52),
            Height = OfficeIMO.OfficeLength.Pixels(48),
            Name = "Layer image",
            AltText = "Absolute layer"
        });
        image.Rotation(17.5).HorizontalFlip(true).VerticalFlip(true).Crop(new OfficeIMO.OfficeImageSourceCrop(0.125D, 0.25D, 0.0625D, 0.1875D));

        string html = workbook.ToHtml(new ExcelHtmlExportOptions {
            ExportProfile = ExcelHtmlExportProfile.SemanticTables
        });

        Assert.Contains("data-officeimo-anchor=\"absolute\"", html, StringComparison.Ordinal);
        Assert.Contains("data-officeimo-x=\"33\"", html, StringComparison.Ordinal);
        Assert.Contains("data-officeimo-y=\"44\"", html, StringComparison.Ordinal);
        Assert.Contains("data-officeimo-layer-kind=\"image\"", html, StringComparison.Ordinal);
        Assert.Contains("data-officeimo-layer-kind=\"chart\"", html, StringComparison.Ordinal);
        HtmlToExcelResult result = OfficeIMO.Html.HtmlConversionDocument.Parse(html).ConvertToExcelWithEvidence();
        using ExcelDocument imported = result.Value;
        ExcelSheet importedSheet = imported.Sheets.Single(importedSheet => importedSheet.Name == "Drawings");

        Assert.Equal(1, result.Images);
        Assert.Equal(1, result.Charts);
        Assert.Empty(result.Report.Diagnostics);
        ExcelChart importedChart = Assert.Single(importedSheet.Charts);
        ExcelImage importedImage = Assert.Single(importedSheet.Images);
        Assert.True(importedImage.HasAbsoluteAnchor);
        Assert.True(importedImage.TryGetAbsoluteAnchorBounds(out OfficeIMO.OfficeLength x, out OfficeIMO.OfficeLength y, out OfficeIMO.OfficeLength width, out OfficeIMO.OfficeLength height));
        Assert.Equal(33, x.ToPixels());
        Assert.Equal(44, y.ToPixels());
        Assert.Equal(52, width.ToPixels());
        Assert.Equal(48, height.ToPixels());
        Assert.Equal(17.5D, importedImage.Rotation, 3);
        Assert.True(importedImage.HorizontalFlip);
        Assert.True(importedImage.VerticalFlip);
        Assert.Equal(0.125D, importedImage.Crop.Left, 3);
        Assert.Equal(0.25D, importedImage.Crop.Top, 3);
        Assert.Equal(0.0625D, importedImage.Crop.Right, 3);
        Assert.Equal(0.1875D, importedImage.Crop.Bottom, 3);
        Assert.True(importedChart.DrawingOrder < importedImage.DrawingOrder);
    }

    [Fact]
    public void ExcelHtml_RejectsCropPairsThatConsumeTheWholeImage() {
        using ExcelDocument workbook = ExcelDocument.Create(new MemoryStream());
        ExcelSheet sheet = workbook.AddSheet("Drawings");
        sheet.Cell(1, 1).Value("Seed");
        sheet.AddImage(OfficeIMO.OfficeLength.Pixels(10), OfficeIMO.OfficeLength.Pixels(10), OnePixelPng, new OfficeIMO.Excel.ExcelImageOptions {
            Width = OfficeIMO.OfficeLength.Pixels(40),
            Height = OfficeIMO.OfficeLength.Pixels(30)
        })
            .Crop(new OfficeIMO.OfficeImageSourceCrop(0.1D, 0D, 0.1D, 0D));
        string html = workbook.ToHtml(new ExcelHtmlExportOptions {
            ExportProfile = ExcelHtmlExportProfile.SemanticTables
        });
        html = System.Text.RegularExpressions.Regex.Replace(
            html, "data-officeimo-crop-left=\"[^\"]*\"", "data-officeimo-crop-left=\"0.75\"");
        html = System.Text.RegularExpressions.Regex.Replace(
            html, "data-officeimo-crop-right=\"[^\"]*\"", "data-officeimo-crop-right=\"0.75\"");

        HtmlToExcelResult result = HtmlConversionDocument.Parse(html).ConvertToExcelWithEvidence();
        using ExcelDocument imported = result.Value;
        ExcelImage image = Assert.Single(imported.Sheets.Single().Images);

        Assert.Equal(0D, image.Crop.Left);
        Assert.Equal(0D, image.Crop.Right);
        Assert.Contains(result.Report.Diagnostics,
            diagnostic => diagnostic.Code == HtmlConversionDiagnosticCodes.SemanticValueInvalid);
    }

    [Fact]
    public void ExcelHtml_QuarterTurnedImagesKeepTheirSizeAndAnchor() {
        using ExcelDocument workbook = ExcelDocument.Create(new MemoryStream());
        ExcelSheet sheet = workbook.AddSheet("Turned");
        sheet.Cell(1, 1).Value("Seed");
        sheet.AddImage("B2", OnePixelPng, new OfficeIMO.Excel.ExcelImageOptions {
            Name = "Cell", Width = OfficeLength.Pixels(120), Height = OfficeLength.Pixels(80), Rotation = 90
        });
        sheet.AddImage("F2:G9", OnePixelPng, new OfficeIMO.Excel.ExcelImageOptions { Name = "Range", Rotation = 270 });
        sheet.AddImage(OfficeLength.Pixels(600), OfficeLength.Pixels(60), OnePixelPng, new OfficeIMO.Excel.ExcelImageOptions {
            Name = "Free", Width = OfficeLength.Pixels(120), Height = OfficeLength.Pixels(80), Rotation = 60
        });

        string html = workbook.ToHtml(new ExcelHtmlExportOptions { ExportProfile = ExcelHtmlExportProfile.SemanticTables });
        using ExcelDocument imported = OfficeIMO.Html.HtmlConversionDocument.Parse(html).ConvertToExcelWithEvidence().Value;

        static string Describe(ExcelImage image) {
            image.TryGetAbsoluteAnchorBounds(out OfficeLength x, out OfficeLength y, out _, out _);
            return $"{image.Name} {image.Width.ToPixels():0}x{image.Height.ToPixels():0} at {x.ToPixels():0},{y.ToPixels():0} " +
                $"R{image.RowIndex}C{image.ColumnIndex} to R{image.ToRowIndex}C{image.ToColumnIndex} turned {image.Rotation:0}";
        }
        Assert.Equal(sheet.Images.Select(Describe), imported["Turned"].Images.Select(Describe));
    }

    [Fact]
    public void ExcelHtml_RoundTripsTwoCellImageAnchors() {
        using ExcelDocument workbook = ExcelDocument.Create(new MemoryStream());
        ExcelSheet sheet = workbook.AddSheet("Anchors");
        sheet.Cell(1, 1).Value("Seed");
        ExcelImage image = sheet.AddImage("B2:D5", OnePixelPng, new OfficeIMO.Excel.ExcelImageOptions {
            ContentType = "image/png",
            OffsetX = OfficeIMO.OfficeLength.Pixels(7),
            OffsetY = OfficeIMO.OfficeLength.Pixels(8),
            EndOffsetX = OfficeIMO.OfficeLength.Pixels(9),
            EndOffsetY = OfficeIMO.OfficeLength.Pixels(10),
            Name = "Range image",
            AltText = "Two-cell anchor"
        });
        image.Rotation(12.5D).HorizontalFlip(true).VerticalFlip(false);

        string html = workbook.ToHtml(new ExcelHtmlExportOptions {
            ExportProfile = ExcelHtmlExportProfile.SemanticTables
        });

        Assert.Contains("data-officeimo-anchor=\"twoCell\"", html, StringComparison.Ordinal);
        Assert.Contains("data-officeimo-to-row=\"6\"", html, StringComparison.Ordinal);
        Assert.Contains("data-officeimo-to-column=\"5\"", html, StringComparison.Ordinal);
        Assert.Contains("data-officeimo-to-offset-x=\"9\"", html, StringComparison.Ordinal);
        Assert.Contains("data-officeimo-to-offset-y=\"10\"", html, StringComparison.Ordinal);
        HtmlToExcelResult result = OfficeIMO.Html.HtmlConversionDocument.Parse(html).ConvertToExcelWithEvidence();
        using ExcelDocument imported = result.Value;
        ExcelSheet importedSheet = imported.Sheets.Single(importedSheet => importedSheet.Name == "Anchors");

        Assert.Equal(1, result.Images);
        Assert.Empty(result.Report.Diagnostics);
        ExcelImage importedImage = Assert.Single(importedSheet.Images);
        Assert.True(importedImage.HasTwoCellAnchor);
        Assert.Equal(2, importedImage.RowIndex);
        Assert.Equal(2, importedImage.ColumnIndex);
        Assert.Equal(7, importedImage.OffsetX.ToPixels());
        Assert.Equal(8, importedImage.OffsetY.ToPixels());
        Assert.Equal(6, importedImage.ToRowIndex);
        Assert.Equal(5, importedImage.ToColumnIndex);
        Assert.Equal(9, importedImage.ToOffsetX.ToPixels());
        Assert.Equal(10, importedImage.ToOffsetY.ToPixels());
        Assert.Equal(12.5D, importedImage.Rotation, 3);
        Assert.True(importedImage.HorizontalFlip);
    }

    [Fact]
    public void ExcelHtml_RoundTripsSameCellTwoCellImageMarkers() {
        using ExcelDocument workbook = ExcelDocument.Create(new MemoryStream());
        ExcelSheet sheet = workbook.AddSheet("SameCellAnchor");
        sheet.Cell(1, 1).Value("Seed");
        sheet.AddImage("B2:B2", OnePixelPng, new OfficeIMO.Excel.ExcelImageOptions { ContentType = "image/png", Name = "Same-cell image", AltText = "Same-cell anchor" })
            .TwoCellEndingMarker(2, 2, OfficeIMO.OfficeLength.Pixels(3), OfficeIMO.OfficeLength.Pixels(4));

        string html = workbook.ToHtml(new ExcelHtmlExportOptions {
            ExportProfile = ExcelHtmlExportProfile.SemanticTables
        });

        Assert.Contains("data-officeimo-to-row=\"2\"", html, StringComparison.Ordinal);
        Assert.Contains("data-officeimo-to-column=\"2\"", html, StringComparison.Ordinal);
        HtmlToExcelResult result = OfficeIMO.Html.HtmlConversionDocument.Parse(html).ConvertToExcelWithEvidence();
        using ExcelDocument imported = result.Value;
        ExcelSheet importedSheet = imported.Sheets.Single(importedSheet => importedSheet.Name == "SameCellAnchor");

        ExcelImage importedImage = Assert.Single(importedSheet.Images);
        Assert.True(importedImage.HasTwoCellAnchor);
        Assert.Equal(2, importedImage.RowIndex);
        Assert.Equal(2, importedImage.ColumnIndex);
        Assert.Equal(2, importedImage.ToRowIndex);
        Assert.Equal(2, importedImage.ToColumnIndex);
        Assert.Equal(3, importedImage.ToOffsetX.ToPixels());
        Assert.Equal(4, importedImage.ToOffsetY.ToPixels());
    }

    [Fact]
    public void ExcelHtml_LoadHonorsSemanticRangeOrigin() {
        using ExcelDocument workbook = ExcelDocument.Create(new MemoryStream());
        ExcelSheet sheet = workbook.AddSheet("Offset");
        sheet.Cell(2, 2).Value("Region");
        sheet.Cell(2, 3).Value("Amount");
        sheet.Cell(3, 2).Value("North");
        sheet.Cell(3, 3).Value(123);
        sheet.AddComment(3, 3, "Aligned comment", "OfficeIMO");

        string html = workbook.ToHtml(new ExcelHtmlExportOptions {
            ExportProfile = ExcelHtmlExportProfile.SemanticTables
        });

        HtmlToExcelResult result = OfficeIMO.Html.HtmlConversionDocument.Parse(html).ConvertToExcelWithEvidence();
        using ExcelDocument imported = result.Value;
        ExcelSheet importedSheet = imported.Sheets.Single(importedSheet => importedSheet.Name == "Offset");

        Assert.True(importedSheet.TryGetCellText(2, 2, out string header));
        Assert.Equal("Region", header);
        Assert.True(importedSheet.TryGetCellText(3, 3, out string amount));
        Assert.Equal("123", amount);
        Assert.False(importedSheet.TryGetCellText(1, 1, out _));
        Assert.Contains(importedSheet.GetComments(), comment => comment.CellReference == "C3" && comment.Text == "Aligned comment");
    }

    [Fact]
    public void ExcelHtml_ExportsEmptySheetWithoutCreatingPlaceholderCell() {
        using ExcelDocument workbook = ExcelDocument.Create(new MemoryStream());
        workbook.AddSheet("Empty");

        string html = workbook.ToHtml(new ExcelHtmlExportOptions {
            ExportProfile = ExcelHtmlExportProfile.SemanticTables,
            EmptyCellText = "(empty)"
        });

        Assert.Contains("No used cells.", html, StringComparison.Ordinal);
        Assert.DoesNotContain("(empty)", html, StringComparison.Ordinal);

        HtmlToExcelResult result = OfficeIMO.Html.HtmlConversionDocument.Parse(html).ConvertToExcelWithEvidence();
        using ExcelDocument imported = result.Value;
        ExcelSheet importedSheet = Assert.Single(imported.Sheets);

        Assert.Equal("Empty", importedSheet.Name);
        Assert.Equal(0, result.Cells);
        Assert.False(importedSheet.TryGetCellText(1, 1, out _));
    }

    [Fact]
    public void ExcelHtml_ReportsTruncationWhenRetainedWindowContainsNoUsedCells() {
        using ExcelDocument workbook = ExcelDocument.Create(new MemoryStream());
        ExcelSheet sheet = workbook.AddSheet("Sparse");
        sheet.Cell(1, ExcelA1.MaxColumns).Value("Far column");
        sheet.Cell(ExcelA1.MaxRows, 1).Value("Far row");

        string html = workbook.ToHtml(new ExcelHtmlExportOptions {
            ExportProfile = ExcelHtmlExportProfile.SemanticTables,
            MaxRowsPerSheet = 2,
            MaxColumnsPerSheet = 2
        });

        Assert.Contains("No cells within export limits.", html, StringComparison.Ordinal);
        Assert.Contains("Columns truncated: 2 of 16384 exported.", html, StringComparison.Ordinal);
        Assert.Contains("Rows truncated: 2 of 1048576 exported.", html, StringComparison.Ordinal);
        Assert.DoesNotContain("No used cells.", html, StringComparison.Ordinal);
    }

    [Fact]
    public void ExcelHtml_RoundTripsHiddenWorksheetVisibility() {
        using ExcelDocument workbook = ExcelDocument.Create(new MemoryStream());
        ExcelSheet visible = workbook.AddSheet("Visible");
        ExcelSheet hidden = workbook.AddSheet("Hidden");
        ExcelSheet veryHidden = workbook.AddSheet("VeryHidden");
        visible.Cell(1, 1).Value("Visible");
        hidden.Cell(1, 1).Value("Hidden");
        veryHidden.Cell(1, 1).Value("Very hidden");
        hidden.Hidden(true);
        veryHidden.VeryHidden(true);

        string html = workbook.ToHtml(new ExcelHtmlExportOptions {
            ExportProfile = ExcelHtmlExportProfile.SemanticTables
        });

        Assert.Contains("data-officeimo-sheet=\"Hidden\" data-officeimo-range=\"A1:A1\" data-officeimo-visibility=\"hidden\"", html, StringComparison.Ordinal);
        Assert.Contains("data-officeimo-sheet=\"VeryHidden\" data-officeimo-range=\"A1:A1\" data-officeimo-visibility=\"veryHidden\"", html, StringComparison.Ordinal);

        HtmlToExcelResult result = OfficeIMO.Html.HtmlConversionDocument.Parse(html).ConvertToExcelWithEvidence();
        using ExcelDocument imported = result.Value;
        ExcelSheet importedVisible = imported.Sheets.Single(sheet => sheet.Name == "Visible");
        ExcelSheet importedHidden = imported.Sheets.Single(sheet => sheet.Name == "Hidden");
        ExcelSheet importedVeryHidden = imported.Sheets.Single(sheet => sheet.Name == "VeryHidden");

        Assert.False(importedVisible.Hidden);
        Assert.False(importedVisible.VeryHidden);
        Assert.True(importedHidden.Hidden);
        Assert.False(importedHidden.VeryHidden);
        Assert.True(importedVeryHidden.VeryHidden);
    }

    [Fact]
    public void ExcelHtml_DoesNotImportEmptyCellTextPlaceholdersAsValues() {
        using ExcelDocument workbook = ExcelDocument.Create(new MemoryStream());
        ExcelSheet sheet = workbook.AddSheet("Placeholders");
        sheet.Cell(1, 1).Value("Left");
        sheet.Cell(1, 3).Value("Right");

        string html = workbook.ToHtml(new ExcelHtmlExportOptions {
            ExportProfile = ExcelHtmlExportProfile.SemanticTables,
            EmptyCellText = "(empty)"
        });

        Assert.Contains("data-officeimo-empty=\"true\">(empty)", html, StringComparison.Ordinal);

        HtmlToExcelResult result = OfficeIMO.Html.HtmlConversionDocument.Parse(html).ConvertToExcelWithEvidence();
        using ExcelDocument imported = result.Value;
        ExcelSheet importedSheet = Assert.Single(imported.Sheets);

        Assert.Equal(2, result.Cells);
        Assert.False(importedSheet.TryGetCellValueSnapshot(1, 2, out _));
    }

    [Fact]
    public void ExcelHtml_LoadCreatesValidWorkbookWhenNoSheetSectionsExist() {
        HtmlToExcelResult result = OfficeIMO.Html.HtmlConversionDocument.Parse("<main><p>No workbook markup</p></main>").ConvertToExcelWithEvidence();
        using ExcelDocument imported = result.Value;

        ExcelSheet importedSheet = Assert.Single(imported.Sheets);
        using var output = new MemoryStream();
        imported.Save(output);

        Assert.Equal("Imported", importedSheet.Name);
        Assert.NotEmpty(output.ToArray());
        HtmlDiagnostic diagnostic = Assert.Single(result.Report.NativeDiagnostics);
        Assert.Equal(HtmlConversionDiagnosticCodes.SemanticContentMissing, diagnostic.Code);
        Assert.Equal(OfficeDiagnosticSeverity.Error, diagnostic.Severity);
        Assert.Equal(OfficeConversionLossKind.Failure, diagnostic.LossKind);
        Assert.Contains("No semantic Excel sheet sections", diagnostic.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void ExcelHtml_LoadPreservesFormulaWhitespaceFromSemanticInventory() {
        string formula = "_xlfn.CONCAT(\"A  B\",\" C\")";
        string html = """
            <main>
              <section class="officeimo-sheet" data-officeimo-sheet="Formulas" data-officeimo-range="A1:A1">
                <table><tr><td>seed</td></tr></table>
                <section class="officeimo-feature officeimo-formulas">
                  <ul class="officeimo-feature-list">
                    <li class="officeimo-feature-item" data-officeimo-cell="A2">
                      <span class="officeimo-feature-label">A2</span><code>CONCAT("A  B"," C")</code>
                    </li>
                  </ul>
                </section>
              </section>
            </main>
            """;

        HtmlToExcelResult result = OfficeIMO.Html.HtmlConversionDocument.Parse(
            html,
            HtmlLoadOptions.CreateTrustedProfile()).ConvertToExcelWithEvidence();
        using ExcelDocument imported = result.Value;
        ExcelSheet importedSheet = Assert.Single(imported.Sheets);

        Assert.Contains(importedSheet.GetFormulaCells(), cell => cell.CellReference == "A2" && cell.Formula == formula);
    }

    [Fact]
    public void ExcelHtml_LoadClearsFallbackTextWhenApplyingSemanticFormula() {
        string html = """
            <main>
              <section class="officeimo-sheet" data-officeimo-sheet="Formulas" data-officeimo-range="A1:A3">
                <table>
                  <tr><td data-officeimo-value-kind="number" data-officeimo-value="1">1</td></tr>
                  <tr><td data-officeimo-value-kind="number" data-officeimo-value="2">2</td></tr>
                  <tr><td data-officeimo-value-kind="formula" data-officeimo-value="SUM(A1:A2)">3</td></tr>
                </table>
                <section class="officeimo-feature officeimo-formulas">
                  <ul class="officeimo-feature-list">
                    <li class="officeimo-feature-item" data-officeimo-cell="A3"><code>SUM(A1:A2)</code></li>
                  </ul>
                </section>
              </section>
            </main>
            """;

        HtmlToExcelResult result = OfficeIMO.Html.HtmlConversionDocument.Parse(
            html,
            HtmlLoadOptions.CreateTrustedProfile()).ConvertToExcelWithEvidence();
        using ExcelDocument imported = result.Value;
        ExcelSheet importedSheet = Assert.Single(imported.Sheets);

        Assert.True(importedSheet.TryGetCellValueSnapshot(3, 1, out ExcelNativeCellValueInfo? snapshot));
        Assert.Equal(ExcelCellValueKind.Formula, snapshot!.Kind);
        Assert.Equal("SUM(A1:A2)", snapshot.RawValue);
    }

    [Fact]
    public void ExcelHtml_RoundTripsSemanticCellValueKinds() {
        using ExcelDocument workbook = ExcelDocument.Create(new MemoryStream());
        ExcelSheet sheet = workbook.AddSheet("Typed");
        sheet.Cell(1, 1).Value("Label");
        sheet.Cell(1, 2).Value("Value");
        sheet.Cell(2, 1).Value("Numeric text");
        sheet.Cell(2, 2).Value("123");
        sheet.Cell(3, 1).Value("Amount");
        sheet.Cell(3, 2).Value(123.45D);
        sheet.Cell(4, 1).Value("Flag");
        sheet.Cell(4, 2).Value(true);

        string html = workbook.ToHtml(new ExcelHtmlExportOptions {
            ExportProfile = ExcelHtmlExportProfile.SemanticTables
        });

        Assert.Contains("data-officeimo-value-kind=\"number\" data-officeimo-value=\"123.45\"", html, StringComparison.Ordinal);
        Assert.Contains("data-officeimo-value-kind=\"boolean\" data-officeimo-value=\"1\"", html, StringComparison.Ordinal);

        HtmlToExcelResult result = OfficeIMO.Html.HtmlConversionDocument.Parse(html).ConvertToExcelWithEvidence();
        using ExcelDocument imported = result.Value;
        ExcelSheet importedSheet = Assert.Single(imported.Sheets);

        Assert.True(importedSheet.TryGetCellValueSnapshot(2, 2, out ExcelNativeCellValueInfo? textSnapshot));
        Assert.Equal(ExcelCellValueKind.Text, textSnapshot!.Kind);
        Assert.True(importedSheet.TryGetCellValueSnapshot(3, 2, out ExcelNativeCellValueInfo? numberSnapshot));
        Assert.Equal(ExcelCellValueKind.Number, numberSnapshot!.Kind);
        Assert.Equal("123.45", numberSnapshot.RawValue);
        Assert.True(importedSheet.TryGetCellValueSnapshot(4, 2, out ExcelNativeCellValueInfo? boolSnapshot));
        Assert.Equal(ExcelCellValueKind.Boolean, boolSnapshot!.Kind);
        Assert.Equal("1", boolSnapshot.RawValue);
    }

    [Fact]
    public void ExcelHtml_RoundTripsSemanticErrorCellValueKind() {
        using ExcelDocument workbook = ExcelDocument.Create(new MemoryStream());
        ExcelSheet sheet = workbook.AddSheet("Errors");
        sheet.Cell(1, 1).Value("Error");
        sheet.Cell(2, 1).Error("#DIV/0!");

        string html = workbook.ToHtml(new ExcelHtmlExportOptions {
            ExportProfile = ExcelHtmlExportProfile.SemanticTables
        });

        Assert.Contains("data-officeimo-value-kind=\"error\" data-officeimo-value=\"#DIV/0!\"", html, StringComparison.Ordinal);

        HtmlToExcelResult result = OfficeIMO.Html.HtmlConversionDocument.Parse(html).ConvertToExcelWithEvidence();
        using ExcelDocument imported = result.Value;
        ExcelSheet importedSheet = Assert.Single(imported.Sheets);

        Assert.True(importedSheet.TryGetCellValueSnapshot(2, 1, out ExcelNativeCellValueInfo? snapshot));
        Assert.Equal(ExcelCellValueKind.Error, snapshot!.Kind);
        Assert.Equal("#DIV/0!", snapshot.RawValue);
    }

    [Fact]
    public void ExcelHtml_MaxRowsPerSheetFiltersFeatureInventoryToExportedRows() {
        using ExcelDocument workbook = ExcelDocument.Create(new MemoryStream());
        ExcelSheet sheet = workbook.AddSheet("Limited");
        sheet.Cell(1, 1).Value("Name");
        sheet.Cell(1, 2).Value("Amount");
        sheet.Cell(2, 1).Value("Visible");
        sheet.Cell(2, 2).Formula("1+1");
        sheet.AddComment(2, 1, "Visible comment", "OfficeIMO");
        sheet.AddChart(OfficeChartType.ColumnClustered, "A1:B2", new OfficeIMO.Excel.ExcelChartOptions { Row = 2, Column = 4, Width = OfficeLength.Pixels(160), Height = OfficeLength.Pixels(90), Title = "Visible Chart" });
        sheet.AddImage(2, 3, OnePixelPng, new OfficeIMO.Excel.ExcelImageOptions {
            Width = OfficeIMO.OfficeLength.Pixels(24),
            Height = OfficeIMO.OfficeLength.Pixels(24),
            Name = "Visible Image",
            AltText = "Visible image"
        });
        sheet.Cell(4, 1).Value("Truncated");
        sheet.Cell(4, 2).Formula("99+1");
        sheet.Cell(5, 1).Value("Also truncated");
        sheet.Cell(5, 2).Value(25);
        sheet.AddComment(4, 1, "Truncated comment", "OfficeIMO");
        sheet.AddChart(OfficeChartType.ColumnClustered, "A4:B5", new OfficeIMO.Excel.ExcelChartOptions { Row = 4, Column = 4, Width = OfficeLength.Pixels(160), Height = OfficeLength.Pixels(90), Title = "Truncated Chart" });
        sheet.AddImage(4, 3, OnePixelPng, new OfficeIMO.Excel.ExcelImageOptions {
            Width = OfficeIMO.OfficeLength.Pixels(24),
            Height = OfficeIMO.OfficeLength.Pixels(24),
            Name = "Truncated Image",
            AltText = "Truncated image"
        });
        sheet.AddImage(OfficeIMO.OfficeLength.Pixels(0), OfficeIMO.OfficeLength.Pixels(2000), OnePixelPng, new OfficeIMO.Excel.ExcelImageOptions {
            Width = OfficeIMO.OfficeLength.Pixels(24),
            Height = OfficeIMO.OfficeLength.Pixels(24),
            Name = "Truncated Absolute Image",
            AltText = "Truncated absolute image"
        });

        string html = workbook.ToHtml(new ExcelHtmlExportOptions {
            ExportProfile = ExcelHtmlExportProfile.SemanticTables,
            MaxRowsPerSheet = 2
        });

        Assert.Contains("Rows truncated: 2 of 5 exported.", html, StringComparison.Ordinal);
        Assert.Contains("1+1", html, StringComparison.Ordinal);
        Assert.Contains("Visible comment", html, StringComparison.Ordinal);
        Assert.Contains("Visible Chart", html, StringComparison.Ordinal);
        Assert.Contains("Visible image", html, StringComparison.Ordinal);
        Assert.DoesNotContain("99+1", html, StringComparison.Ordinal);
        Assert.DoesNotContain("Truncated comment", html, StringComparison.Ordinal);
        Assert.DoesNotContain("Truncated Chart", html, StringComparison.Ordinal);
        Assert.DoesNotContain("Truncated image", html, StringComparison.Ordinal);
        Assert.DoesNotContain("Truncated absolute image", html, StringComparison.Ordinal);
    }

    [Fact]
    public void ExcelHtml_LoadPreservesRawTextCellWhitespace() {
        string value = "A  B\n C";
        string html = """
            <main>
              <section class="officeimo-sheet" data-officeimo-sheet="Whitespace" data-officeimo-range="A1:A1">
                <table>
                  <tr><td data-officeimo-value-kind="text" data-officeimo-value="A  B&#10; C">A B C</td></tr>
                </table>
              </section>
            </main>
            """;

        HtmlToExcelResult result = OfficeIMO.Html.HtmlConversionDocument.Parse(html).ConvertToExcelWithEvidence();
        using ExcelDocument imported = result.Value;
        using var stream = new MemoryStream();
        imported.Save(stream);
        stream.Position = 0;
        using ExcelDocument persisted = ExcelDocument.Load(stream, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly });
        ExcelSheet importedSheet = Assert.Single(persisted.Sheets);

        Assert.True(importedSheet.TryGetCellValueSnapshot(1, 1, out ExcelNativeCellValueInfo? snapshot));
        Assert.Equal(ExcelCellValueKind.Text, snapshot!.Kind);
        Assert.Equal(value, snapshot.Text);
    }

    [Fact]
    public void ExcelHtml_LoadPreservesCommentTextWhitespace() {
        string html = """
            <main>
              <section class="officeimo-sheet" data-officeimo-sheet="Comments" data-officeimo-range="A1:A1">
                <table><tr><td>seed</td></tr></table>
                <section class="officeimo-feature officeimo-comments">
                  <ul class="officeimo-feature-list">
                    <li class="officeimo-feature-item" data-officeimo-cell="A1">
                      <span class="officeimo-feature-label">A1</span>
                      <p>Line 1&#10;Line 2  with  spacing</p>
                    </li>
                  </ul>
                </section>
              </section>
            </main>
            """;

        HtmlToExcelResult result = OfficeIMO.Html.HtmlConversionDocument.Parse(html).ConvertToExcelWithEvidence();
        using ExcelDocument imported = result.Value;
        var comment = Assert.Single(imported.Sheets[0].GetComments());

        Assert.Equal("Line 1\nLine 2  with  spacing", comment.Text);
    }

    [Fact]
    public void ExcelHtml_RoundTripsScatterChartXValuesInSemanticChartData() {
        using ExcelDocument workbook = ExcelDocument.Create(new MemoryStream());
        ExcelSheet sheet = workbook.AddSheet("Scatter");
        var data = new OfficeChartData(
            new[] { "1.5", "2.5" },
            new[] { new OfficeSeries("Points", new[] { 10D, 20D }) {
                XValues = new[] { 1.5D, 2.5D },
                ChartType = OfficeChartType.Scatter,
                AxisGroup = OfficeChartAxisGroup.Primary
            } });
        sheet.AddChart(OfficeChartType.Scatter, data, new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 1, Width = OfficeLength.Pixels(320), Height = OfficeLength.Pixels(180), Title = "Scatter" });

        string html = workbook.ToHtml(new ExcelHtmlExportOptions {
            ExportProfile = ExcelHtmlExportProfile.SemanticTables
        });

        Assert.Contains("data-officeimo-x=\"1.5\"", html, StringComparison.Ordinal);
        Assert.Contains("data-officeimo-x=\"2.5\"", html, StringComparison.Ordinal);

        HtmlToExcelResult result = OfficeIMO.Html.HtmlConversionDocument.Parse(html).ConvertToExcelWithEvidence();
        using ExcelDocument imported = result.Value;
        ExcelChart chart = Assert.Single(imported.Sheets.Single(sheet => sheet.Name == "Scatter").Charts);
        Assert.True(chart.TryGetSnapshot(out ExcelChartInfo snapshot));
        OfficeSeries series = Assert.Single(snapshot.Data.Series);
        Assert.Equal(new[] { 1.5D, 2.5D }, series.XValues);
        Assert.Equal(new[] { 10D, 20D }, series.Values);
    }

    [Fact]
    public void ExcelHtml_RoundTripsVariableLengthScatterSeriesInSemanticChartData() {
        using ExcelDocument workbook = ExcelDocument.Create(new MemoryStream());
        ExcelSheet sheet = workbook.AddSheet("Scatter");
        var data = new OfficeChartData(
            new[] { "1", "2", "3" },
            new[] {
                new OfficeSeries("Forecast", new[] { 10D, 20D, 30D }) {
                    XValues = new[] { 1D, 2D, 3D },
                    ChartType = OfficeChartType.Scatter,
                    AxisGroup = OfficeChartAxisGroup.Primary
                },
                new OfficeSeries("Outliers", new[] { 40D, 50D }) {
                    XValues = new[] { 4D, 5D },
                    ChartType = OfficeChartType.Scatter,
                    AxisGroup = OfficeChartAxisGroup.Primary
                }
            });
        sheet.AddChart(OfficeChartType.Scatter, data, new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 1, Width = OfficeLength.Pixels(320), Height = OfficeLength.Pixels(180), Title = "Scatter" });

        string html = workbook.ToHtml(new ExcelHtmlExportOptions {
            ExportProfile = ExcelHtmlExportProfile.SemanticTables
        });

        Assert.Contains("data-officeimo-x=\"5\"", html, StringComparison.Ordinal);

        HtmlToExcelResult result = OfficeIMO.Html.HtmlConversionDocument.Parse(html).ConvertToExcelWithEvidence();
        using ExcelDocument imported = result.Value;
        ExcelChart chart = Assert.Single(imported.Sheets.Single(sheet => sheet.Name == "Scatter").Charts);
        Assert.True(chart.TryGetSnapshot(out ExcelChartInfo snapshot));
        Assert.Equal(new[] { 1D, 2D, 3D }, snapshot.Data.Series[0].XValues);
        Assert.Equal(new[] { 10D, 20D, 30D }, snapshot.Data.Series[0].Values);
        Assert.Equal(new[] { 4D, 5D }, snapshot.Data.Series[1].XValues);
        Assert.Equal(new[] { 40D, 50D }, snapshot.Data.Series[1].Values);
    }

    [Fact]
    public void ExcelChart_ScatterSnapshotPrefersLiveRangesOverCachedValues() {
        using ExcelDocument workbook = ExcelDocument.Create(new MemoryStream());
        ExcelSheet sheet = workbook.AddSheet("ScatterLive");
        var data = new OfficeChartData(
            new[] { "1", "2" },
            new[] { new OfficeSeries("Points", new[] { 10D, 20D }) {
                XValues = new[] { 1D, 2D },
                ChartType = OfficeChartType.Scatter,
                AxisGroup = OfficeChartAxisGroup.Primary
            } });
        ExcelChart chart = sheet.AddChart(OfficeChartType.Scatter, data, new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 5, Width = OfficeLength.Pixels(320), Height = OfficeLength.Pixels(180), Title = "Scatter" });
        ExcelChartDataRange range = chart.DataRange!;
        ExcelSheet dataSheet = workbook[range.SheetName];

        dataSheet.Cell(range.CategoryStartRow, range.CategoryStartColumn).Value(3D);
        dataSheet.Cell(range.CategoryStartRow + 1, range.CategoryStartColumn).Value(4D);
        dataSheet.Cell(range.SeriesStartRow, range.SeriesStartColumn).Value(30D);
        dataSheet.Cell(range.SeriesStartRow + 1, range.SeriesStartColumn).Value(40D);

        Assert.True(chart.TryGetSnapshot(out ExcelChartInfo snapshot));
        OfficeSeries series = Assert.Single(snapshot.Data.Series);
        Assert.Equal(new[] { 3D, 4D }, series.XValues);
        Assert.Equal(new[] { 30D, 40D }, series.Values);
    }

    [Fact]
    public void ExcelHtml_RoundTripsComboChartSeriesTypesInSemanticChartData() {
        using ExcelDocument workbook = ExcelDocument.Create(new MemoryStream());
        ExcelSheet sheet = workbook.AddSheet("Combo");
        var data = new OfficeChartData(
            new[] { "Q1", "Q2" },
            new[] {
                new OfficeSeries("Sales", new[] { 10D, 20D }) {
                    ChartType = OfficeChartType.ColumnClustered,
                    AxisGroup = OfficeChartAxisGroup.Primary
                },
                new OfficeSeries("Trend", new[] { 12D, 22D }) {
                    ChartType = OfficeChartType.Line,
                    AxisGroup = OfficeChartAxisGroup.Primary
                }
            });
        sheet.AddChart(OfficeChartType.ColumnClustered, data, new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 1, Width = OfficeLength.Pixels(320), Height = OfficeLength.Pixels(180), Title = "Combo" });

        string html = workbook.ToHtml(new ExcelHtmlExportOptions {
            ExportProfile = ExcelHtmlExportProfile.SemanticTables
        });

        Assert.Contains("data-officeimo-chart-type=\"ColumnClustered\"", html, StringComparison.Ordinal);
        Assert.Contains("data-officeimo-chart-type=\"Line\"", html, StringComparison.Ordinal);

        HtmlToExcelResult result = OfficeIMO.Html.HtmlConversionDocument.Parse(html).ConvertToExcelWithEvidence();
        using ExcelDocument imported = result.Value;
        ExcelChart chart = Assert.Single(imported.Sheets.Single(sheet => sheet.Name == "Combo").Charts);
        Assert.True(chart.TryGetSnapshot(out ExcelChartInfo snapshot));
        Assert.Collection(
            snapshot.Data.Series,
            series => Assert.Equal(OfficeChartType.ColumnClustered, series.ChartType ?? snapshot.ChartType),
            series => Assert.Equal(OfficeChartType.Line, series.ChartType));
    }

    [Fact]
    public void ExcelHtml_OmitsMixedRadialChartBeforeCreatingNativeArtifact() {
        using ExcelDocument workbook = ExcelDocument.Create(new MemoryStream());
        ExcelSheet sheet = workbook.AddSheet("Mixed");
        sheet.AddChart(OfficeChartType.Pie, new OfficeChartData(new[] { "A", "B" }, new[] {
            new OfficeSeries("Slice", new[] { 2D, 3D }) {
                ChartType = OfficeChartType.Pie,
                AxisGroup = OfficeChartAxisGroup.Primary
            }
        }), new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 1, Title = "Mixed chart" });
        string html = workbook.ToHtml(new ExcelHtmlExportOptions {
            ExportProfile = ExcelHtmlExportProfile.SemanticTables
        });
        int rowType = html.IndexOf("<tr data-officeimo-chart-type=\"Pie\"", StringComparison.Ordinal);
        Assert.True(rowType >= 0);
        html = html.Remove(rowType, "<tr data-officeimo-chart-type=\"Pie\"".Length)
            .Insert(rowType, "<tr data-officeimo-chart-type=\"Line\"");

        HtmlToExcelResult result = OfficeIMO.Html.HtmlConversionDocument.Parse(html).ConvertToExcelWithEvidence();
        using ExcelDocument imported = result.Value;
        Assert.Empty(imported.Sheets.Single(item => item.Name == "Mixed").Charts);
        Assert.Equal(0, result.Charts);
        Assert.Contains(result.Report.Diagnostics, diagnostic => diagnostic.Code == HtmlConversionDiagnosticCodes.ContentOmitted);
    }

    [Fact]
    public void ExcelHtml_OmitsRadialSeriesUnderNonRadialChartBeforeCreatingNativeArtifact() {
        using ExcelDocument workbook = ExcelDocument.Create(new MemoryStream());
        ExcelSheet sheet = workbook.AddSheet("Mixed");
        sheet.AddChart(OfficeChartType.Line, new OfficeChartData(new[] { "A", "B" }, new[] {
            new OfficeSeries("Slice", new[] { 2D, 3D }) {
                ChartType = OfficeChartType.Line,
                AxisGroup = OfficeChartAxisGroup.Primary
            }
        }), new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 1, Title = "Mixed chart" });
        string html = workbook.ToHtml(new ExcelHtmlExportOptions {
            ExportProfile = ExcelHtmlExportProfile.SemanticTables
        });
        int rowType = html.IndexOf("<tr data-officeimo-chart-type=\"Line\"", StringComparison.Ordinal);
        Assert.True(rowType >= 0);
        html = html.Remove(rowType, "<tr data-officeimo-chart-type=\"Line\"".Length)
            .Insert(rowType, "<tr data-officeimo-chart-type=\"Pie\"");

        HtmlToExcelResult result = OfficeIMO.Html.HtmlConversionDocument.Parse(html).ConvertToExcelWithEvidence();
        using ExcelDocument imported = result.Value;
        Assert.Empty(imported.Sheets.Single(item => item.Name == "Mixed").Charts);
        Assert.Equal(0, result.Charts);
        Assert.Contains(result.Report.Diagnostics, diagnostic => diagnostic.Code == HtmlConversionDiagnosticCodes.ContentOmitted);
    }

    [Fact]
    public void PowerPointHtml_RoundTripsScatterChartXValuesInSemanticChartData() {
        using PowerPointDocument presentation = PowerPointDocument.Create(new MemoryStream());
        PowerPointSlide slide = presentation.AddSlide();
        var data = new OfficeChartData(new[] { "1.5", "2.5" }, new[] {
            new OfficeSeries("Forecast", new[] { 10D, 20D }) { XValues = new[] { 1.5D, 2.5D } }
        });
        slide.AddChart(OfficeChartType.Scatter, data, new OfficeIMO.PowerPoint.PowerPointChartOptions { Left = global::OfficeIMO.OfficeLength.Points(72), Top = global::OfficeIMO.OfficeLength.Points(96), Width = global::OfficeIMO.OfficeLength.Points(240), Height = global::OfficeIMO.OfficeLength.Points(140) }).Title("Scatter");

        string html = presentation.ToHtml(new PowerPointHtmlExportOptions {
            ExportProfile = PowerPointHtmlExportProfile.SemanticSlides
        });

        Assert.Contains("data-officeimo-x=\"1.5\"", html, StringComparison.Ordinal);
        Assert.Contains("data-officeimo-x=\"2.5\"", html, StringComparison.Ordinal);

        HtmlToPowerPointResult result = OfficeIMO.Html.HtmlConversionDocument.Parse(html).ConvertToPowerPointWithEvidence();
        using PowerPointDocument imported = result.Value;
        PowerPointChart importedChart = Assert.Single(imported.Slides[0].Charts);
        Assert.True(importedChart.TryGetOfficeSnapshot(out OfficeChartSnapshot snapshot));
        OfficeSeries series = Assert.Single(snapshot.Data.Series);
        Assert.Equal(new[] { 1.5D, 2.5D }, series.XValues);
        Assert.Equal(new[] { 10D, 20D }, series.Values);
    }

    [Fact]
    public void PowerPointHtml_RoundTripsBubbleChartSizesInSemanticChartData() {
        using PowerPointDocument presentation =
            PowerPointDocument.Create(new MemoryStream());
        PowerPointSlide slide = presentation.AddSlide();
        OfficeColor seriesColor = OfficeColor.FromRgba(17, 34, 51, 128);
        OfficeColor pointColor = OfficeColor.FromRgba(68, 85, 102, 96);
        OfficeColor outlineColor = OfficeColor.FromRgba(119, 136, 153, 64);
        var data = new OfficeChartData(new[] { "1.5", "2.5" }, new[] {
            OfficeSeries.CreateBubble("Portfolio",
                new[] { 1.5D, 2.5D },
                new[] { 10D, 20D },
                new[] { 4D, 9D },
                seriesColor,
                new OfficeColor?[] { pointColor, null },
                showInLegend: false,
                markerOutlineColor: outlineColor,
                markerOutlineWidth: global::OfficeIMO.OfficeLength.Points(1.5D)),
            OfficeSeries.CreateBubble("No outline",
                new[] { 1.5D, 2.5D },
                new[] { 8D, 16D },
                new[] { 3D, 7D },
                color: OfficeColor.Parse("#AABBCC"),
                pointColors: null,
                showInLegend: true,
                markerOutlineColor: null,
                markerOutlineWidth: null,
                showMarkerOutline: false)
        });
        slide.AddChart(OfficeChartType.Bubble, data, new OfficeIMO.PowerPoint.PowerPointChartOptions { Left = global::OfficeIMO.OfficeLength.Points(72), Top = global::OfficeIMO.OfficeLength.Points(96), Width = global::OfficeIMO.OfficeLength.Points(240), Height = global::OfficeIMO.OfficeLength.Points(140) })
            .Title("Bubble")
            .BubbleSizing(145U, OfficeChartBubbleSizeMode.Width);

        string html = presentation.ToHtml(new PowerPointHtmlExportOptions {
            ExportProfile = PowerPointHtmlExportProfile.SemanticSlides
        });

        Assert.Contains("data-officeimo-bubble-size=\"4\"", html,
            StringComparison.Ordinal);
        Assert.Contains("data-officeimo-bubble-size=\"9\"", html,
            StringComparison.Ordinal);
        Assert.Contains("data-officeimo-bubble-scale=\"145\"", html,
            StringComparison.Ordinal);
        Assert.Contains("data-officeimo-bubble-size-mode=\"Width\"", html,
            StringComparison.Ordinal);
        Assert.Contains("data-officeimo-show-in-legend=\"false\"", html,
            StringComparison.Ordinal);
        Assert.Contains("data-officeimo-series-color=\"#11223380\"", html,
            StringComparison.Ordinal);
        Assert.Contains("data-officeimo-point-color=\"#44556660\"", html,
            StringComparison.Ordinal);
        Assert.Contains("data-officeimo-outline-color=\"#77889940\"", html,
            StringComparison.Ordinal);
        Assert.Contains("data-officeimo-outline-width=\"1.5\"", html,
            StringComparison.Ordinal);
        Assert.Contains("data-officeimo-show-outline=\"false\"", html,
            StringComparison.Ordinal);

        HtmlToPowerPointResult result =
            HtmlConversionDocument.Parse(html).ConvertToPowerPointWithEvidence();
        using PowerPointDocument imported = result.Value;
        PowerPointChart importedChart = Assert.Single(imported.Slides[0].Charts);
        Assert.True(importedChart.TryGetOfficeSnapshot(out OfficeChartSnapshot snapshot));
        Assert.Equal(OfficeChartType.Bubble, snapshot.ChartType);
        Assert.Equal(2, snapshot.Data.Series.Count);
        OfficeSeries series = snapshot.Data.Series[0];
        Assert.Equal(new[] { 1.5D, 2.5D }, series.XValues);
        Assert.Equal(new[] { 10D, 20D }, series.Values);
        Assert.Equal(new[] { 4D, 9D }, series.BubbleSizes);
        Assert.False(series.ShowInLegend);
        Assert.Equal(seriesColor, series.Color);
        Assert.Equal(pointColor, series.PointColors![0]);
        Assert.Null(series.PointColors[1]);
        Assert.Equal(outlineColor, series.MarkerOutlineColor);
        Assert.Equal(1.5D, series.MarkerOutlineWidth?.ToPoints());
        Assert.True(series.ShowMarkerOutline);
        Assert.False(snapshot.Data.Series[1].ShowMarkerOutline);
        Assert.Equal(145D, snapshot.BubbleScalePercent);
        Assert.Equal(OfficeChartBubbleSizeMode.Width, snapshot.BubbleSizeMode);
        Assert.DoesNotContain(result.Report.Diagnostics,
            diagnostic => diagnostic.Code == HtmlConversionDiagnosticCodes.ContentOmitted ||
                          diagnostic.Code == HtmlConversionDiagnosticCodes.ContentApproximated);
    }

    [Fact]
    public void PowerPointHtml_CreatesBubblePlaceholderDataWithoutSemanticTable() {
        string html = """
            <main>
              <section class="officeimo-slide">
                <section class="officeimo-feature officeimo-charts">
                  <ul class="officeimo-feature-list">
                    <li class="officeimo-feature-item">
                      <span class="officeimo-feature-label">Bubble inventory</span>
                      <div class="officeimo-feature-meta">Type: Bubble; Series: 2; Categories: 3</div>
                    </li>
                  </ul>
                </section>
              </section>
            </main>
            """;

        HtmlToPowerPointResult result =
            HtmlConversionDocument.Parse(html).ConvertToPowerPointWithEvidence();
        using PowerPointDocument imported = result.Value;
        PowerPointChart chart = Assert.Single(imported.Slides[0].Charts);

        Assert.True(chart.TryGetOfficeSnapshot(out OfficeChartSnapshot snapshot));
        Assert.Equal(OfficeChartType.Bubble, snapshot.ChartType);
        Assert.Equal(2, snapshot.Data.Series.Count);
        Assert.All(snapshot.Data.Series, series => {
            Assert.Equal(3, series.XValues!.Count);
            Assert.Equal(3, series.BubbleSizes!.Count);
        });
        Assert.Contains(result.Report.Diagnostics,
            diagnostic => diagnostic.Code ==
                          HtmlConversionDiagnosticCodes.ContentApproximated);
    }

    [Theory]
    [InlineData(null, false)]
    [InlineData("1e20", false)]
    [InlineData("0.00001", false)]
    [InlineData("1e20", true)]
    [InlineData("0.00001", true)]
    public void PowerPointHtml_RejectsInvalidBubbleMetadata(string? outlineWidth, bool seriesOutline) {
        using PowerPointDocument presentation =
            PowerPointDocument.Create(new MemoryStream());
        PowerPointSlide slide = presentation.AddSlide();
        var data = new OfficeChartData(new[] { "1.5", "2.5" }, new[] {
            OfficeSeries.CreateBubble("Portfolio",
                new[] { 1.5D, 2.5D },
                new[] { 10D, 20D },
                new[] { 4D, 9D })
        });
        slide.AddChart(OfficeChartType.Bubble, data, new OfficeIMO.PowerPoint.PowerPointChartOptions { Left = global::OfficeIMO.OfficeLength.Points(72), Top = global::OfficeIMO.OfficeLength.Points(96), Width = global::OfficeIMO.OfficeLength.Points(240), Height = global::OfficeIMO.OfficeLength.Points(140) });
        string html = presentation.ToHtml(new PowerPointHtmlExportOptions {
            ExportProfile = PowerPointHtmlExportProfile.SemanticSlides
        });
        html = outlineWidth == null
            ? html.Replace(" data-officeimo-x=\"1.5\"", string.Empty)
                .Replace(" data-officeimo-x=\"2.5\"", string.Empty)
            : seriesOutline
                ? html.Replace(" data-officeimo-outline-width=", " data-officeimo-original-outline-width=")
                    .Replace("<tbody><tr", "<tbody><tr data-officeimo-outline-width=\"" + outlineWidth + "\"")
                : html.Replace("data-officeimo-x=\"1.5\"",
                    "data-officeimo-x=\"1.5\" data-officeimo-point-outline-width=\"" + outlineWidth + "\"");

        HtmlToPowerPointResult result =
            HtmlConversionDocument.Parse(html).ConvertToPowerPointWithEvidence();
        using PowerPointDocument imported = result.Value;

        Assert.Empty(imported.Slides[0].Charts);
        Assert.Contains(result.Report.Diagnostics,
            diagnostic => diagnostic.Code ==
                          HtmlConversionDiagnosticCodes.ContentOmitted);
    }

    [Fact]
    public void PowerPointHtml_RejectsXValuesOnMismatchedNonScatterSeries() {
        using PowerPointDocument presentation = PowerPointDocument.Create(new MemoryStream());
        PowerPointSlide slide = presentation.AddSlide();
        var data = new OfficeChartData(new[] { "A", "B" }, new[] {
            new OfficeSeries("Actual", new[] { 10D, 20D })
        });
        slide.AddChart(OfficeChartType.ColumnClustered, data, new OfficeIMO.PowerPoint.PowerPointChartOptions { Left = global::OfficeIMO.OfficeLength.Points(72), Top = global::OfficeIMO.OfficeLength.Points(96), Width = global::OfficeIMO.OfficeLength.Points(240), Height = global::OfficeIMO.OfficeLength.Points(140) }).Title("Columns");

        string html = presentation.ToHtml(new PowerPointHtmlExportOptions {
            ExportProfile = PowerPointHtmlExportProfile.SemanticSlides
        });
        html = html.Replace("<td>10</td>", "<td data-officeimo-x=\"1\">10</td>")
            .Replace("<td>20</td>", string.Empty);

        HtmlToPowerPointResult result = HtmlConversionDocument.Parse(html).ConvertToPowerPointWithEvidence();
        using PowerPointDocument imported = result.Value;
        PowerPointChart importedChart = Assert.Single(imported.Slides[0].Charts);

        Assert.True(importedChart.TryGetOfficeSnapshot(out OfficeChartSnapshot snapshot));
        OfficeSeries series = Assert.Single(snapshot.Data.Series);
        Assert.Equal(2, series.Values.Count);
        Assert.Null(series.XValues);
        Assert.Contains(result.Report.Diagnostics,
            diagnostic => diagnostic.Code == HtmlConversionDiagnosticCodes.ContentApproximated);
    }

    [Fact]
    public void PowerPointHtml_RoundTripsVariableLengthScatterSeriesInSemanticChartData() {
        using PowerPointDocument presentation = PowerPointDocument.Create(new MemoryStream());
        PowerPointSlide slide = presentation.AddSlide();
        var data = new OfficeChartData(new[] { "1", "2", "3" }, new[] {
            new OfficeSeries("Forecast", new[] { 10D, 20D, 30D }) { XValues = new[] { 1D, 2D, 3D } },
            new OfficeSeries("Outliers", new[] { 40D, 50D }) { XValues = new[] { 4D, 5D } }
        });
        slide.AddChart(OfficeChartType.Scatter, data, new OfficeIMO.PowerPoint.PowerPointChartOptions { Left = global::OfficeIMO.OfficeLength.Points(72), Top = global::OfficeIMO.OfficeLength.Points(96), Width = global::OfficeIMO.OfficeLength.Points(240), Height = global::OfficeIMO.OfficeLength.Points(140) }).Title("Scatter");

        string html = presentation.ToHtml(new PowerPointHtmlExportOptions {
            ExportProfile = PowerPointHtmlExportProfile.SemanticSlides
        });

        Assert.Contains("data-officeimo-x=\"5\"", html, StringComparison.Ordinal);

        HtmlToPowerPointResult result = OfficeIMO.Html.HtmlConversionDocument.Parse(html).ConvertToPowerPointWithEvidence();
        using PowerPointDocument imported = result.Value;
        PowerPointChart importedChart = Assert.Single(imported.Slides[0].Charts);
        Assert.True(importedChart.TryGetOfficeSnapshot(out OfficeChartSnapshot snapshot));
        Assert.Equal(new[] { 1D, 2D, 3D }, snapshot.Data.Series[0].XValues);
        Assert.Equal(new[] { 10D, 20D, 30D }, snapshot.Data.Series[0].Values);
        Assert.Equal(new[] { 4D, 5D }, snapshot.Data.Series[1].XValues);
        Assert.Equal(new[] { 40D, 50D }, snapshot.Data.Series[1].Values);
    }

    [Fact]
    public void PowerPointHtml_ExportsSemanticSlidesWithExtractionProof() {
        using PowerPointDocument presentation = PowerPointDocument.Create(new MemoryStream());
        PowerPointSlide slide = presentation.AddSlide();
        slide.AddTitle("Roadmap");
        slide.AddTextBox("HTML end to end");
        slide.Notes.Text = "Presenter reminder";
        using (var image = new MemoryStream(OnePixelPng)) {
            PowerPointImage picture = slide.AddImage(image, OfficeIMO.OfficeLength.Points(72), OfficeIMO.OfficeLength.Points(140), OfficeIMO.OfficeLength.Points(72), OfficeIMO.OfficeLength.Points(72));
            picture.Name = "Architecture badge";
            picture.AltText = "Reusable renderer badge";
        }

        OfficeChartData chartData = new(
            new[] { "Q1", "Q2", "Q3" },
            new[] { new OfficeSeries("Actual", new[] { 10D, 18D, 24D }) });
        slide.AddChart(OfficeChartType.ColumnClustered, chartData, new OfficeIMO.PowerPoint.PowerPointChartOptions { Left = global::OfficeIMO.OfficeLength.Points(180), Top = global::OfficeIMO.OfficeLength.Points(130), Width = global::OfficeIMO.OfficeLength.Points(260), Height = global::OfficeIMO.OfficeLength.Points(150) }).Title("Pipeline");

        string html = presentation.ToHtml(new PowerPointHtmlExportOptions {
            ExportProfile = PowerPointHtmlExportProfile.SemanticSlides
        });

        Assert.Contains("data-officeimo-profile=\"PowerPointSemanticSlides\"", html, StringComparison.Ordinal);
        Assert.Contains(">Roadmap</span></p>", html, StringComparison.Ordinal);
        Assert.Contains("HTML end to end", html, StringComparison.Ordinal);
        Assert.Contains("Presenter reminder", html, StringComparison.Ordinal);
        Assert.Contains("officeimo-source-markdown", html, StringComparison.Ordinal);
        Assert.Contains("officeimo-images", html, StringComparison.Ordinal);
        Assert.Contains("Reusable renderer badge", html, StringComparison.Ordinal);
        Assert.Contains("data:image/png;base64", html, StringComparison.Ordinal);
        Assert.Contains("Pipeline", html, StringComparison.Ordinal);
        Assert.Contains("ClusteredColumn", html, StringComparison.Ordinal);
        Assert.Contains("officeimo-chart-data", html, StringComparison.Ordinal);
        Assert.Contains("<th>Q2</th>", html, StringComparison.Ordinal);
        Assert.Contains("<td>18</td>", html, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData(OfficeChartType.ColumnClustered, "ColumnClustered")]
    [InlineData(OfficeChartType.BarClustered, "BarClustered")]
    public void PowerPointHtml_ExportsPositionedReviewSlides(OfficeChartType type, string expectedKind) {
        using PowerPointDocument presentation = PowerPointDocument.Create(new MemoryStream());
        PowerPointSlide slide = presentation.AddSlide();
        slide.AddTextBox("Positioned",global::OfficeIMO.OfficeLength.Points(72),global::OfficeIMO.OfficeLength.Points(96),global::OfficeIMO.OfficeLength.Points(240),global::OfficeIMO.OfficeLength.Points(60));
        using (var image = new MemoryStream(OnePixelPng)) {
            PowerPointImage picture = slide.AddImage(image, OfficeIMO.OfficeLength.Points(72), OfficeIMO.OfficeLength.Points(180), OfficeIMO.OfficeLength.Points(72), OfficeIMO.OfficeLength.Points(72));
            picture.AltText = "Positioned image";
        }

        OfficeChartData chartData = new(
            new[] { "Q1", "Q2", "Q3" },
            new[] { new OfficeSeries("Actual", new[] { 8D, 13D, 21D }) });
        slide.AddChart(type, chartData, new OfficeIMO.PowerPoint.PowerPointChartOptions { Left = global::OfficeIMO.OfficeLength.Points(180), Top = global::OfficeIMO.OfficeLength.Points(180), Width = global::OfficeIMO.OfficeLength.Points(260), Height = global::OfficeIMO.OfficeLength.Points(150) }).Title("Positioned Pipeline");

        string html = presentation.ToHtml(new PowerPointHtmlExportOptions {
            ExportProfile = PowerPointHtmlExportProfile.VisualReview
        });

        Assert.Contains("data-officeimo-profile=\"PowerPointVisualReview\"", html, StringComparison.Ordinal);
        Assert.Contains("data-officeimo-visual-boundary=\"positioned-review\"", html, StringComparison.Ordinal);
        Assert.Contains("left:72pt;top:96pt;width:240pt;height:60pt", html, StringComparison.Ordinal);
        Assert.Contains("Positioned", html, StringComparison.Ordinal);
        Assert.Contains("data:image/png;base64", html, StringComparison.Ordinal);
        Assert.Contains("officeimo-chart-rendered", html, StringComparison.Ordinal);
        Assert.Contains("data-officeimo-visual-owner=\"OfficeIMO.Core\"", html, StringComparison.Ordinal);
        Assert.Contains("data-officeimo-chart-kind=\"" + expectedKind + "\"", html, StringComparison.Ordinal);
        Assert.Contains("<svg", html, StringComparison.OrdinalIgnoreCase);
        Assert.Contains("Positioned Pipeline", html, StringComparison.Ordinal);
    }

    [Fact]
    public void PowerPointHtml_SemanticSlidesSkipHiddenShapesByDefault() {
        using PowerPointDocument presentation = PowerPointDocument.Create(new MemoryStream());
        PowerPointSlide slide = presentation.AddSlide();
        slide.AddTextBox("Visible briefing");
        PowerPointTextBox hidden = slide.AddTextBox("Hidden briefing");
        hidden.Hidden = true;
        using (var image = new MemoryStream(OnePixelPng)) {
            PowerPointImage hiddenPicture = slide.AddImage(image, OfficeIMO.OfficeLength.Points(80), OfficeIMO.OfficeLength.Points(90), OfficeIMO.OfficeLength.Points(120), OfficeIMO.OfficeLength.Points(72));
            hiddenPicture.Name = "Hidden image marker";
            hiddenPicture.Hidden = true;
        }

        OfficeChartData hiddenChartData = new(
            new[] { "Q1", "Q2" },
            new[] { new OfficeSeries("Hidden", new[] { 10D, 18D }) });
        PowerPointChart hiddenChart = slide.AddChart(OfficeChartType.ColumnClustered, hiddenChartData, new OfficeIMO.PowerPoint.PowerPointChartOptions { Left = global::OfficeIMO.OfficeLength.Points(120), Top = global::OfficeIMO.OfficeLength.Points(90), Width = global::OfficeIMO.OfficeLength.Points(240), Height = global::OfficeIMO.OfficeLength.Points(140) });
        hiddenChart.Title("Hidden chart marker");
        hiddenChart.Hidden = true;

        string html = presentation.ToHtml(new PowerPointHtmlExportOptions {
            ExportProfile = PowerPointHtmlExportProfile.SemanticSlides
        });

        Assert.Contains("Visible briefing", html, StringComparison.Ordinal);
        Assert.DoesNotContain("Hidden briefing", html, StringComparison.Ordinal);
        Assert.DoesNotContain("Hidden image marker", html, StringComparison.Ordinal);
        Assert.DoesNotContain("Hidden chart marker", html, StringComparison.Ordinal);

        string htmlWithHidden = presentation.ToHtml(new PowerPointHtmlExportOptions {
            ExportProfile = PowerPointHtmlExportProfile.SemanticSlides,
            IncludeHiddenShapes = true
        });

        Assert.Contains("Hidden briefing", htmlWithHidden, StringComparison.Ordinal);
        Assert.Contains("Hidden image marker", htmlWithHidden, StringComparison.Ordinal);
        Assert.Contains("Hidden chart marker", htmlWithHidden, StringComparison.Ordinal);
    }

    [Fact]
    public void PowerPointHtml_VisualReviewIncludesInheritedLayoutShapes() {
        using PowerPointDocument presentation = PowerPointDocument.Create(new MemoryStream());
        PowerPointSlide slide = presentation.AddSlide();
        slide.AddTextBox("Layout footer", OfficeLength.Points(24), OfficeLength.Points(200),
            OfficeLength.Points(200), OfficeLength.Points(24));
        using var fixture = new MemoryStream();
        presentation.Save(fixture);
        fixture.Position = 0;
        using (var package = PresentationDocument.Open(fixture, true)) {
            SlidePart slidePart = package.PresentationPart!.SlideParts.Single();
            P.Shape layoutShape = slidePart.Slide.CommonSlideData!.ShapeTree!.Elements<P.Shape>().Single();
            layoutShape.Remove();
            slidePart.SlideLayoutPart!.SlideLayout.CommonSlideData!.ShapeTree!.Append(layoutShape);
        }
        fixture.Position = 0;
        using var edited = PowerPointDocument.Load(fixture);

        string html = edited.ToHtml(new PowerPointHtmlExportOptions {
            ExportProfile = PowerPointHtmlExportProfile.VisualReview
        });

        Assert.Contains("Layout footer", html, StringComparison.Ordinal);
        Assert.Contains("left:24pt;top:200pt;width:200pt;height:24pt", html, StringComparison.Ordinal);
    }

    [Fact]
    public void PowerPointHtml_VisualReviewPreservesPositionedTextBoxLineBreaks() {
        using PowerPointDocument presentation = PowerPointDocument.Create(new MemoryStream());
        PowerPointSlide slide = presentation.AddSlide();
        slide.AddTextBox("Agenda\n  Owner",global::OfficeIMO.OfficeLength.Points(72),global::OfficeIMO.OfficeLength.Points(96),global::OfficeIMO.OfficeLength.Points(240),global::OfficeIMO.OfficeLength.Points(60));

        string html = presentation.ToHtml(new PowerPointHtmlExportOptions {
            ExportProfile = PowerPointHtmlExportProfile.VisualReview
        });

        Assert.Contains("white-space:pre-wrap", html, StringComparison.Ordinal);
        Assert.Contains("Agenda\n  Owner", html, StringComparison.Ordinal);
    }

    [Fact]
    public void PowerPointHtml_VisualReviewPreservesShapeFlipTransforms() {
        using PowerPointDocument presentation = PowerPointDocument.Create(new MemoryStream());
        PowerPointSlide slide = presentation.AddSlide();
        PowerPointTextBox textBox = slide.AddTextBox("Flipped",global::OfficeIMO.OfficeLength.Points(72),global::OfficeIMO.OfficeLength.Points(96),global::OfficeIMO.OfficeLength.Points(240),global::OfficeIMO.OfficeLength.Points(60));
        textBox.Rotation = 12.5D;
        textBox.HorizontalFlip = true;
        textBox.VerticalFlip = true;

        string html = presentation.ToHtml(new PowerPointHtmlExportOptions {
            ExportProfile = PowerPointHtmlExportProfile.VisualReview
        });

        Assert.Contains("transform:rotate(12.5deg) scaleX(-1) scaleY(-1);", html, StringComparison.Ordinal);
    }

    [Fact]
    public void PowerPointHtml_CapabilityGalleryWritesSharedManifestForRichPresentation() {
        using PowerPointDocument presentation = PowerPointDocument.Create(new MemoryStream());
        PowerPointSlide slide = presentation.AddSlide();
        slide.AddTitle("Gallery Roadmap");
        slide.AddTextBox("Positioned proof",global::OfficeIMO.OfficeLength.Points(72),global::OfficeIMO.OfficeLength.Points(96),global::OfficeIMO.OfficeLength.Points(240),global::OfficeIMO.OfficeLength.Points(60));
        slide.Notes.Text = "Gallery notes";
        using (var image = new MemoryStream(OnePixelPng)) {
            PowerPointImage picture = slide.AddImage(image, OfficeIMO.OfficeLength.Points(72), OfficeIMO.OfficeLength.Points(180), OfficeIMO.OfficeLength.Points(72), OfficeIMO.OfficeLength.Points(72));
            picture.AltText = "Gallery picture";
        }

        PowerPointTable table = slide.AddTable(2, 2, new PowerPointTableOptions { Left = global::OfficeIMO.OfficeLength.Points(72), Top = global::OfficeIMO.OfficeLength.Points(280), Width = global::OfficeIMO.OfficeLength.Points(220), Height = global::OfficeIMO.OfficeLength.Points(80) });
        table.GetCell(0, 0).Text = "Milestone";
        table.GetCell(0, 1).Text = "State";
        table.GetCell(1, 0).Text = "HTML";
        table.GetCell(1, 1).Text = "Rich proof";

        OfficeChartData chartData = new(
            new[] { "Q1", "Q2", "Q3" },
            new[] { new OfficeSeries("Actual", new[] { 8D, 13D, 21D }) });
        slide.AddChart(OfficeChartType.ColumnClustered, chartData, new OfficeIMO.PowerPoint.PowerPointChartOptions { Left = global::OfficeIMO.OfficeLength.Points(180), Top = global::OfficeIMO.OfficeLength.Points(180), Width = global::OfficeIMO.OfficeLength.Points(260), Height = global::OfficeIMO.OfficeLength.Points(150) }).Title("Gallery Pipeline");

        string directory = Path.Combine(Path.GetTempPath(), "OfficeIMO.HtmlOfficeAdapters", Guid.NewGuid().ToString("N"));
        HtmlCapabilityGalleryManifest manifest = presentation.SaveHtmlCapabilityGallery(directory, new PowerPointHtmlCapabilityGalleryOptions {
            ScenarioId = "powerpoint-gallery-rich",
            Title = "PowerPoint Gallery Rich"
        });

        Assert.Equal("powerpoint-gallery-rich", manifest.Result.Scenario.Id);
        Assert.Equal(HtmlConversionProfile.PositionedReview, manifest.Profile);
        Assert.Equal(new[] {
            OfficeHtmlConversionProfile.PowerPointSemanticSlides,
            OfficeHtmlConversionProfile.PowerPointVisualReview
        }, manifest.OfficeProfiles);
        Assert.Equal(2, manifest.Result.Artifacts.Count);
        Assert.Contains(manifest.Expectations, expectation => expectation.Feature == "text boxes" && expectation.Outcome == HtmlCapabilityGalleryExpectationOutcome.Preserved);
        Assert.Contains(manifest.Expectations, expectation => expectation.Feature == "tables" && expectation.Outcome == HtmlCapabilityGalleryExpectationOutcome.Preserved);
        Assert.Contains(manifest.Expectations, expectation => expectation.Feature == "pictures" && expectation.Outcome == HtmlCapabilityGalleryExpectationOutcome.VisualProof);
        Assert.Contains(manifest.Expectations, expectation => expectation.Feature == "charts" && expectation.Outcome == HtmlCapabilityGalleryExpectationOutcome.Preserved);
        Assert.Contains(manifest.Result.Diagnostics, diagnostic => diagnostic.Code == "PowerPointChartVisualReviewRendered");
        Assert.Contains(manifest.Result.Diagnostics, diagnostic => diagnostic.Code == "PowerPointChartSemanticDataPreserved");
        Assert.DoesNotContain(manifest.Result.Diagnostics, diagnostic => diagnostic.Code == "PowerPointChartVisualPlaceholder");

        string semanticPath = Path.Combine(directory, "powerpoint-gallery-rich.semantic.html");
        string visualPath = Path.Combine(directory, "powerpoint-gallery-rich.visual.html");
        string manifestJsonPath = Path.Combine(directory, "powerpoint-gallery-rich.manifest.json");
        Assert.True(File.Exists(semanticPath));
        Assert.True(File.Exists(visualPath));
        Assert.True(File.Exists(manifestJsonPath));
        string semanticHtml = File.ReadAllText(semanticPath);
        Assert.Contains("Gallery notes", semanticHtml, StringComparison.Ordinal);
        Assert.Contains("Milestone", semanticHtml, StringComparison.Ordinal);
        Assert.Contains("officeimo-chart-data", semanticHtml, StringComparison.Ordinal);
        Assert.Contains("<th>Q2</th>", semanticHtml, StringComparison.Ordinal);
        Assert.Contains("<td>13</td>", semanticHtml, StringComparison.Ordinal);
        Assert.Contains("Rich proof", File.ReadAllText(visualPath), StringComparison.Ordinal);
        string visualHtml = File.ReadAllText(visualPath);
        Assert.Contains("officeimo-chart-rendered", visualHtml, StringComparison.Ordinal);
        Assert.Contains("data-officeimo-visual-owner=\"OfficeIMO.Core\"", visualHtml, StringComparison.Ordinal);
        Assert.Contains("<svg", visualHtml, StringComparison.OrdinalIgnoreCase);

        string manifestJson = File.ReadAllText(manifestJsonPath);
        using JsonDocument json = JsonDocument.Parse(manifestJson);
        JsonElement root = json.RootElement;
        Assert.Equal("officeimo.html.capability-gallery", root.GetProperty("schemaId").GetString());
        Assert.Equal("powerpoint-gallery-rich", root.GetProperty("scenario").GetProperty("id").GetString());
        Assert.Equal("PositionedReview", root.GetProperty("profile").GetProperty("id").GetString());
        JsonElement officeProfiles = root.GetProperty("officeProfiles");
        Assert.Equal(2, officeProfiles.GetArrayLength());
        Assert.Equal("PowerPointSemanticSlides", officeProfiles[0].GetProperty("id").GetString());
        Assert.Equal("PowerPointVisualReview", officeProfiles[1].GetProperty("id").GetString());
        Assert.Equal("OfficeIMO.Drawing", officeProfiles[1].GetProperty("visualPrimitiveOwner").GetString());
        Assert.Equal(2, root.GetProperty("artifacts").GetArrayLength());
        Assert.Contains("tables", manifestJson, StringComparison.Ordinal);
        Assert.Contains("PowerPointChartSemanticDataPreserved", manifestJson, StringComparison.Ordinal);
        Assert.Contains("PowerPointChartVisualReviewRendered", manifestJson, StringComparison.Ordinal);
        Assert.DoesNotContain("PowerPointChartVisualPlaceholder", manifestJson, StringComparison.Ordinal);
        Assert.Contains("positioned review", manifestJson, StringComparison.Ordinal);
    }

    [Fact]
    public void PowerPointHtml_LoadsSemanticRichPresentationBackToNativePresentation() {
        using PowerPointDocument presentation = PowerPointDocument.Create(new MemoryStream());
        PowerPointSlide slide = presentation.AddSlide();
        slide.AddTitle("Roundtrip Roadmap");
        slide.AddTextBox("HTML end to end",global::OfficeIMO.OfficeLength.Points(72),global::OfficeIMO.OfficeLength.Points(96),global::OfficeIMO.OfficeLength.Points(240),global::OfficeIMO.OfficeLength.Points(60));
        slide.Notes.Text = "Presenter reminder";
        using (var image = new MemoryStream(OnePixelPng)) {
            PowerPointImage picture = slide.AddImage(image, OfficeIMO.OfficeLength.Points(72), OfficeIMO.OfficeLength.Points(180), OfficeIMO.OfficeLength.Points(72), OfficeIMO.OfficeLength.Points(72));
            picture.Name = "Architecture badge";
            picture.AltText = "Reusable renderer badge";
        }

        PowerPointTable table = slide.AddTable(2, 2, new PowerPointTableOptions { Left = global::OfficeIMO.OfficeLength.Points(72), Top = global::OfficeIMO.OfficeLength.Points(280), Width = global::OfficeIMO.OfficeLength.Points(220), Height = global::OfficeIMO.OfficeLength.Points(80) });
        table.GetCell(0, 0).Text = "Milestone";
        table.GetCell(0, 1).Text = "State";
        table.GetCell(1, 0).Text = "HTML";
        table.GetCell(1, 1).Text = "Rich proof";

        OfficeChartData chartData = new(
            new[] { "Q1", "Q2", "Q3" },
            new[] { new OfficeSeries("Actual", new[] { 10D, 18D, 24D }) });
        slide.AddChart(OfficeChartType.ColumnClustered, chartData, new OfficeIMO.PowerPoint.PowerPointChartOptions { Left = global::OfficeIMO.OfficeLength.Points(180), Top = global::OfficeIMO.OfficeLength.Points(130), Width = global::OfficeIMO.OfficeLength.Points(260), Height = global::OfficeIMO.OfficeLength.Points(150) }).Title("Pipeline");

        string html = presentation.ToHtml(new PowerPointHtmlExportOptions {
            ExportProfile = PowerPointHtmlExportProfile.SemanticSlides
        });

        Assert.Contains("Position: 72pt, 180pt", html, StringComparison.Ordinal);
        Assert.Contains("Position: 180pt, 130pt", html, StringComparison.Ordinal);
        Assert.Contains("Size: 260pt x 150pt", html, StringComparison.Ordinal);
        HtmlToPowerPointResult result = OfficeIMO.Html.HtmlConversionDocument.Parse(html).ConvertToPowerPointWithEvidence();
        using PowerPointDocument imported = result.Value;
        PowerPointSlide importedSlide = imported.Slides[0];

        Assert.Equal(1, result.Slides);
        Assert.True(result.TextBoxes >= 2);
        Assert.Equal(1, result.Tables);
        Assert.Equal(1, result.Pictures);
        Assert.Equal(1, result.Charts);
        Assert.Equal(1, result.Notes);
        Assert.DoesNotContain(result.Report.Diagnostics, diagnostic => diagnostic.Message.Contains("placeholder values", StringComparison.Ordinal));
        Assert.Contains(importedSlide.TextBoxes, textBox => textBox.Text.Contains("Roundtrip Roadmap", StringComparison.Ordinal));
        Assert.Contains(importedSlide.TextBoxes, textBox => textBox.Text.Contains("HTML end to end", StringComparison.Ordinal));
        Assert.Contains(importedSlide.Tables, importedTable => importedTable.GetCell(1, 1).Text == "Rich proof");
        PowerPointImage importedPicture = Assert.Single(importedSlide.Images);
        Assert.Equal("Reusable renderer badge", importedPicture.AltText);
        Assert.Equal(72D, importedPicture.Left.ToPoints(), 3);
        Assert.Equal(180D, importedPicture.Top.ToPoints(), 3);
        PowerPointChart importedChart = Assert.Single(importedSlide.Charts);
        Assert.Equal(180D, importedChart.Left.ToPoints(), 3);
        Assert.Equal(130D, importedChart.Top.ToPoints(), 3);
        Assert.Equal(260D, importedChart.Width.ToPoints(), 3);
        Assert.Equal(150D, importedChart.Height.ToPoints(), 3);
        Assert.True(importedChart.TryGetOfficeSnapshot(out OfficeChartSnapshot snapshot));
        Assert.Equal(new[] { "Q1", "Q2", "Q3" }, snapshot.Data.Categories);
        OfficeSeries importedSeries = Assert.Single(snapshot.Data.Series);
        Assert.Equal("Actual", importedSeries.Name);
        Assert.Equal(new[] { 10D, 18D, 24D }, importedSeries.Values);
        Assert.Contains("Presenter reminder", importedSlide.Notes.Text, StringComparison.Ordinal);

        string roundTripHtml = imported.ToHtml(new PowerPointHtmlExportOptions {
            ExportProfile = PowerPointHtmlExportProfile.SemanticSlides
        });

        Assert.Contains("data-officeimo-profile=\"PowerPointSemanticSlides\"", roundTripHtml, StringComparison.Ordinal);
        Assert.Contains("Roundtrip Roadmap", roundTripHtml, StringComparison.Ordinal);
        Assert.Contains("Rich proof", roundTripHtml, StringComparison.Ordinal);
        Assert.Contains("Reusable renderer badge", roundTripHtml, StringComparison.Ordinal);
        Assert.Contains("Pipeline", roundTripHtml, StringComparison.Ordinal);
        Assert.Contains("officeimo-chart-data", roundTripHtml, StringComparison.Ordinal);
        Assert.Contains("<th>Q2</th>", roundTripHtml, StringComparison.Ordinal);
        Assert.Contains("<td>18</td>", roundTripHtml, StringComparison.Ordinal);
        Assert.Contains("Presenter reminder", roundTripHtml, StringComparison.Ordinal);
        Assert.Contains("data:image/png;base64", roundTripHtml, StringComparison.Ordinal);
    }

    [Fact]
    public void PowerPointHtml_RoundTripsOffSlidePicturePosition() {
        using PowerPointDocument presentation = PowerPointDocument.Create(new MemoryStream());
        PowerPointSlide slide = presentation.AddSlide();
        using (var image = new MemoryStream(OnePixelPng)) {
            slide.AddImage(image, OfficeIMO.OfficeLength.Points(-18), OfficeIMO.OfficeLength.Points(-12), OfficeIMO.OfficeLength.Points(72), OfficeIMO.OfficeLength.Points(72));
        }

        string html = presentation.ToHtml(new PowerPointHtmlExportOptions {
            ExportProfile = PowerPointHtmlExportProfile.SemanticSlides
        });

        Assert.Contains("Position: -18pt, -12pt", html, StringComparison.Ordinal);
        HtmlToPowerPointResult result = OfficeIMO.Html.HtmlConversionDocument.Parse(html).ConvertToPowerPointWithEvidence();
        using PowerPointDocument imported = result.Value;

        PowerPointImage picture = Assert.Single(imported.Slides[0].Images);
        Assert.Equal(-18D, picture.Left.ToPoints(), 3);
        Assert.Equal(-12D, picture.Top.ToPoints(), 3);
    }

    [Fact]
    public void PowerPointHtml_RoundTripsPictureTransforms() {
        using PowerPointDocument presentation = PowerPointDocument.Create(new MemoryStream());
        PowerPointSlide slide = presentation.AddSlide();
        using (var image = new MemoryStream(OnePixelPng)) {
            PowerPointImage picture = slide.AddImage(image, OfficeIMO.OfficeLength.Points(80), OfficeIMO.OfficeLength.Points(90), OfficeIMO.OfficeLength.Points(120), OfficeIMO.OfficeLength.Points(72));
            // Exercise a deliberately stretched source frame rather than the contain default.
            picture.Resize(OfficeLength.Points(120), OfficeLength.Points(72));
            picture.Position(OfficeLength.Points(80), OfficeLength.Points(90));
            picture.Name = "Transformed picture";
            picture.AltText = "Transformed alt";
            picture.Rotation = 23.5D;
            picture.HorizontalFlip = true;
            picture.VerticalFlip = true;
            picture.CropPercent(10D, 20D, 5D, 15D);
        }

        string html = presentation.ToHtml(new PowerPointHtmlExportOptions {
            ExportProfile = PowerPointHtmlExportProfile.SemanticSlides
        });

        Assert.Contains("data-officeimo-rotation=\"23.5\"", html, StringComparison.Ordinal);
        Assert.Contains("data-officeimo-flip-horizontal=\"true\"", html, StringComparison.Ordinal);
        Assert.Contains("data-officeimo-flip-vertical=\"true\"", html, StringComparison.Ordinal);
        Assert.Contains("data-officeimo-crop-left=\"0.1\"", html, StringComparison.Ordinal);
        HtmlToPowerPointResult result = OfficeIMO.Html.HtmlConversionDocument.Parse(html).ConvertToPowerPointWithEvidence();
        using PowerPointDocument imported = result.Value;

        PowerPointImage importedPicture = Assert.Single(imported.Slides[0].Images);
        Assert.Equal("Transformed alt", importedPicture.AltText);
        Assert.Equal(80D, importedPicture.Left.ToPoints(), 3);
        Assert.Equal(90D, importedPicture.Top.ToPoints(), 3);
        Assert.Equal(120D, importedPicture.Width.ToPoints(), 3);
        Assert.Equal(72D, importedPicture.Height.ToPoints(), 3);
        Assert.Equal(23.5D, importedPicture.Rotation!.Value, 3);
        Assert.True(importedPicture.HorizontalFlip);
        Assert.True(importedPicture.VerticalFlip);
        Assert.Equal(0.1D, importedPicture.Crop.Left, 3);
        Assert.Equal(0.2D, importedPicture.Crop.Top, 3);
        Assert.Equal(0.05D, importedPicture.Crop.Right, 3);
        Assert.Equal(0.15D, importedPicture.Crop.Bottom, 3);
    }

    [Fact]
    public void PowerPointHtml_RejectsCropPairsThatConsumeTheWholePicture() {
        using PowerPointDocument presentation = PowerPointDocument.Create(new MemoryStream());
        PowerPointSlide slide = presentation.AddSlide();
        using (var image = new MemoryStream(OnePixelPng)) {
            slide.AddImage(image, OfficeIMO.OfficeLength.Points(40), OfficeIMO.OfficeLength.Points(40), OfficeIMO.OfficeLength.Points(80), OfficeIMO.OfficeLength.Points(60))
                .CropPercent(10D, 0D, 10D, 0D);
        }
        string html = presentation.ToHtml(new PowerPointHtmlExportOptions {
            ExportProfile = PowerPointHtmlExportProfile.SemanticSlides
        });
        html = System.Text.RegularExpressions.Regex.Replace(
            html, "data-officeimo-crop-left=\"[^\"]*\"", "data-officeimo-crop-left=\"0.75\"");
        html = System.Text.RegularExpressions.Regex.Replace(
            html, "data-officeimo-crop-right=\"[^\"]*\"", "data-officeimo-crop-right=\"0.75\"");

        HtmlToPowerPointResult result = HtmlConversionDocument.Parse(html).ConvertToPowerPointWithEvidence();
        using PowerPointDocument imported = result.Value;
        PowerPointImage picture = Assert.Single(imported.Slides[0].Images);

        Assert.Equal(0D, picture.Crop.Left);
        Assert.Equal(0D, picture.Crop.Right);
        Assert.Contains(result.Report.Diagnostics,
            diagnostic => diagnostic.Code == HtmlConversionDiagnosticCodes.SemanticValueInvalid);
    }

    [Fact]
    public void PowerPointHtml_RoundTripsChartTransformsAndMixedDrawingOrder() {
        using PowerPointDocument presentation = PowerPointDocument.Create(new MemoryStream());
        PowerPointSlide slide = presentation.AddSlide();
        OfficeChartData chartData = new(
            new[] { "Q1", "Q2" },
            new[] { new OfficeSeries("Actual", new[] { 10D, 18D }) });
        PowerPointChart chart = slide.AddChart(OfficeChartType.ColumnClustered, chartData, new OfficeIMO.PowerPoint.PowerPointChartOptions { Left = global::OfficeIMO.OfficeLength.Points(120), Top = global::OfficeIMO.OfficeLength.Points(90), Width = global::OfficeIMO.OfficeLength.Points(240), Height = global::OfficeIMO.OfficeLength.Points(140) });
        chart.Title("Transform chart");
        chart.Rotation = 18.75D;
        chart.HorizontalFlip = true;
        chart.VerticalFlip = true;
        using (var image = new MemoryStream(OnePixelPng)) {
            PowerPointImage picture = slide.AddImage(image, OfficeIMO.OfficeLength.Points(96), OfficeIMO.OfficeLength.Points(100), OfficeIMO.OfficeLength.Points(80), OfficeIMO.OfficeLength.Points(64));
            picture.Name = "Top picture";
        }

        string html = presentation.ToHtml(new PowerPointHtmlExportOptions {
            ExportProfile = PowerPointHtmlExportProfile.SemanticSlides
        });

        Assert.Contains("data-officeimo-layer-kind=\"chart\"", html, StringComparison.Ordinal);
        Assert.Contains("data-officeimo-layer-kind=\"picture\"", html, StringComparison.Ordinal);
        Assert.Contains("data-officeimo-rotation=\"18.75\"", html, StringComparison.Ordinal);
        HtmlToPowerPointResult result = OfficeIMO.Html.HtmlConversionDocument.Parse(html).ConvertToPowerPointWithEvidence();
        using PowerPointDocument imported = result.Value;
        PowerPointSlide importedSlide = imported.Slides[0];

        Assert.Equal(1, result.Charts);
        Assert.Equal(1, result.Pictures);
        Assert.Empty(result.Report.Diagnostics);
        PowerPointChart importedChart = Assert.Single(importedSlide.Charts);
        PowerPointImage importedPicture = Assert.Single(importedSlide.Images);
        Assert.Equal(18.75D, importedChart.Rotation!.Value, 3);
        Assert.True(importedChart.HorizontalFlip);
        Assert.True(importedChart.VerticalFlip);
        Assert.True(importedChart.DrawingOrder < importedPicture.DrawingOrder);
    }

    [Fact]
    public void PowerPointHtml_VisualReviewStretchesPositionedPicturesToAuthoredShape() {
        using PowerPointDocument presentation = PowerPointDocument.Create(new MemoryStream());
        PowerPointSlide slide = presentation.AddSlide();
        using (var image = new MemoryStream(OnePixelPng)) {
            slide.AddImage(image, OfficeIMO.OfficeLength.Points(40), OfficeIMO.OfficeLength.Points(50), OfficeIMO.OfficeLength.Points(180), OfficeIMO.OfficeLength.Points(60));
        }

        string html = presentation.ToHtml(new PowerPointHtmlExportOptions { ExportProfile = PowerPointHtmlExportProfile.VisualReview, Style = OfficeHtmlStyle.Report });

        Assert.Matches(
            @"(?s)\.officeimo-shape-picture img,.*?display:\s*block;.*?width:\s*100%;.*?height:\s*100%;.*?\.officeimo-shape-picture img\s*\{\s*object-fit:\s*fill;",
            html);
    }

    [Fact]
    public void PowerPointHtml_LoadCreatesDistinctSlidesForEachSemanticSection() {
        string html = """
            <main>
              <section class="officeimo-slide"><p>First slide</p></section>
              <section class="officeimo-slide"><p>Second slide</p></section>
            </main>
            """;

        HtmlToPowerPointResult result = OfficeIMO.Html.HtmlConversionDocument.Parse(html).ConvertToPowerPointWithEvidence();
        using PowerPointDocument imported = result.Value;

        Assert.Equal(2, result.Slides);
        Assert.Equal(2, imported.Slides.Count);
        Assert.Contains(imported.Slides[0].TextBoxes, textBox => textBox.Text.Contains("First slide", StringComparison.Ordinal));
        Assert.Contains(imported.Slides[1].TextBoxes, textBox => textBox.Text.Contains("Second slide", StringComparison.Ordinal));
    }

    [Fact]
    public void PowerPointHtml_RoundTripsHiddenSlideStateWhenIncluded() {
        using PowerPointDocument presentation = PowerPointDocument.Create(new MemoryStream());
        PowerPointSlide slide = presentation.AddSlide();
        slide.AddTextBox("Hidden briefing");
        slide.Hidden = true;

        string html = presentation.ToHtml(new PowerPointHtmlExportOptions {
            ExportProfile = PowerPointHtmlExportProfile.SemanticSlides,
            IncludeHiddenSlides = true
        });

        Assert.Contains("data-officeimo-hidden=\"true\"", html, StringComparison.Ordinal);

        HtmlToPowerPointResult result = OfficeIMO.Html.HtmlConversionDocument.Parse(html).ConvertToPowerPointWithEvidence();
        using PowerPointDocument imported = result.Value;
        PowerPointSlide importedSlide = Assert.Single(imported.Slides);
        Assert.True(importedSlide.Hidden);
        Assert.Contains(importedSlide.TextBoxes, textBox => textBox.Text.Contains("Hidden briefing", StringComparison.Ordinal));
    }

    [Fact]
    public void PowerPointHtml_LoadPreservesSlideTextWhitespace() {
        string html = """
            <main>
              <section class="officeimo-slide">
                <p>Line 1&#10;Line 2  with  spacing</p>
                <table>
                  <tr><td>A  B</td><td>First&#10;Second</td></tr>
                </table>
              </section>
            </main>
            """;

        HtmlToPowerPointResult result = OfficeIMO.Html.HtmlConversionDocument.Parse(html).ConvertToPowerPointWithEvidence();
        using PowerPointDocument imported = result.Value;
        PowerPointSlide slide = imported.Slides[0];
        PowerPointTextBox textBox = Assert.Single(slide.TextBoxes);
        PowerPointTable table = Assert.Single(slide.Tables);

        Assert.Equal("Line 1" + Environment.NewLine + "Line 2  with  spacing", textBox.Text);
        Assert.Equal("A  B", table.GetCell(0, 0).Text);
        Assert.Equal("First" + Environment.NewLine + "Second", table.GetCell(0, 1).Text);
    }

    [Fact]
    public void PowerPointHtml_LoadPreservesChartKindFromSemanticInventory() {
        using PowerPointDocument presentation = PowerPointDocument.Create(new MemoryStream());
        PowerPointSlide slide = presentation.AddSlide();
        OfficeChartData chartData = new(
            new[] { "Q1", "Q2" },
            new[] { new OfficeSeries("Actual", new[] { 10D, 12D }) });
        slide.AddChart(OfficeChartType.Line, chartData, new OfficeIMO.PowerPoint.PowerPointChartOptions { Left = global::OfficeIMO.OfficeLength.Points(72), Top = global::OfficeIMO.OfficeLength.Points(96), Width = global::OfficeIMO.OfficeLength.Points(240), Height = global::OfficeIMO.OfficeLength.Points(140) }).Title("Trend");

        string html = presentation.ToHtml(new PowerPointHtmlExportOptions {
            ExportProfile = PowerPointHtmlExportProfile.SemanticSlides
        });

        HtmlToPowerPointResult result = OfficeIMO.Html.HtmlConversionDocument.Parse(html).ConvertToPowerPointWithEvidence();
        using PowerPointDocument imported = result.Value;
        PowerPointChart importedChart = Assert.Single(imported.Slides[0].Charts);

        Assert.True(importedChart.TryGetOfficeSnapshot(out OfficeChartSnapshot snapshot));
        Assert.Equal(OfficeChartType.Line, snapshot.ChartType);
    }

    [Fact]
    public void PowerPointHtml_LoadPreservesBlankChartCategories() {
        string html = """
            <main>
              <section class="officeimo-slide">
                <section class="officeimo-feature officeimo-charts">
                  <ul class="officeimo-feature-list">
                    <li class="officeimo-feature-item">
                      <span class="officeimo-feature-label">Blank category</span>
                      <div class="officeimo-feature-meta">Type: ClusteredColumn; Series: 1; Categories: 3</div>
                      <table class="officeimo-chart-data">
                        <thead><tr><th></th><th>Q1</th><th></th><th>Q3</th></tr></thead>
                        <tbody><tr><th>Actual</th><td>10</td><td>12</td><td>14</td></tr></tbody>
                      </table>
                    </li>
                  </ul>
                </section>
              </section>
            </main>
            """;

        HtmlToPowerPointResult result = OfficeIMO.Html.HtmlConversionDocument.Parse(html).ConvertToPowerPointWithEvidence();
        using PowerPointDocument imported = result.Value;
        PowerPointChart importedChart = Assert.Single(imported.Slides[0].Charts);

        Assert.True(importedChart.TryGetOfficeSnapshot(out OfficeChartSnapshot snapshot));
        Assert.Equal(new[] { "Q1", string.Empty, "Q3" }, snapshot.Data.Categories);
        Assert.DoesNotContain(result.Report.Diagnostics, diagnostic => diagnostic.Message.Contains("placeholder values", StringComparison.Ordinal));
    }

    [Theory]
    [InlineData("StackedLine", OfficeChartType.LineStacked)]
    [InlineData("StackedLine100", OfficeChartType.LineStacked100)]
    public void PowerPointHtml_LoadPreservesStackedLineChartKinds(string chartKind, OfficeChartType expectedKind) {
        string html = $$"""
            <main>
              <section class="officeimo-slide">
                <section class="officeimo-feature officeimo-charts">
                  <ul class="officeimo-feature-list">
                    <li class="officeimo-feature-item">
                      <span class="officeimo-feature-label">Stacked trend</span>
                      <div class="officeimo-feature-meta">Type: {{chartKind}}; Series: 2; Categories: 2</div>
                      <table class="officeimo-chart-data">
                        <thead><tr><th></th><th>Q1</th><th>Q2</th></tr></thead>
                        <tbody>
                          <tr><th>Actual</th><td>10</td><td>12</td></tr>
                          <tr><th>Plan</th><td>8</td><td>11</td></tr>
                        </tbody>
                      </table>
                    </li>
                  </ul>
                </section>
              </section>
            </main>
            """;

        HtmlToPowerPointResult result = OfficeIMO.Html.HtmlConversionDocument.Parse(html).ConvertToPowerPointWithEvidence();
        using PowerPointDocument imported = result.Value;
        PowerPointChart importedChart = Assert.Single(imported.Slides[0].Charts);

        Assert.True(importedChart.TryGetOfficeSnapshot(out OfficeChartSnapshot snapshot));
        Assert.Equal(expectedKind, snapshot.ChartType);
        Assert.Equal(2, snapshot.Data.Series.Count);
    }

    [Theory]
    [InlineData("ClusteredBar")]
    [InlineData("StackedColumn")]
    [InlineData("Area")]
    [InlineData("Radar")]
    public void PowerPointHtml_LoadDegradesExportedChartKindsInsteadOfDroppingChart(string chartKind) {
        string html = $$"""
            <main>
              <section class="officeimo-slide">
                <section class="officeimo-feature officeimo-charts">
                  <ul class="officeimo-feature-list">
                    <li class="officeimo-feature-item">
                      <span class="officeimo-feature-label">Imported chart</span>
                      <div class="officeimo-feature-meta">Type: {{chartKind}}; Series: 1; Categories: 2</div>
                      <table class="officeimo-chart-data">
                        <thead><tr><th></th><th>Q1</th><th>Q2</th></tr></thead>
                        <tbody><tr><th>Actual</th><td>10</td><td>12</td></tr></tbody>
                      </table>
                    </li>
                  </ul>
                </section>
              </section>
            </main>
            """;

        HtmlToPowerPointResult result = OfficeIMO.Html.HtmlConversionDocument.Parse(html).ConvertToPowerPointWithEvidence();
        using PowerPointDocument imported = result.Value;
        PowerPointChart importedChart = Assert.Single(imported.Slides[0].Charts);

        Assert.Equal(1, result.Charts);
        Assert.True(importedChart.TryGetOfficeSnapshot(out OfficeChartSnapshot snapshot));
        Assert.Equal(OfficeChartType.ColumnClustered, snapshot.ChartType);
        Assert.Contains(result.Report.Diagnostics, diagnostic => diagnostic.Message.Contains("used chart kind '" + chartKind + "' and was imported as a clustered column fallback", StringComparison.Ordinal));
    }

    [Fact]
    public void PowerPointHtml_LoadPreservesHeadingLikePresenterNotes() {
        string html = """
            <main>
              <section class="officeimo-slide">
                <p>Notes slide</p>
                <pre class="officeimo-source-markdown"># Notes slide

            ## Body section
            ### Notes
            This is regular slide content, not presenter notes.

            ### Notes
            # Follow up
            Keep this line</pre>
              </section>
            </main>
            """;

        HtmlToPowerPointResult result = OfficeIMO.Html.HtmlConversionDocument.Parse(html).ConvertToPowerPointWithEvidence();
        using PowerPointDocument imported = result.Value;

        Assert.Equal(1, result.Notes);
        Assert.DoesNotContain("This is regular slide content", imported.Slides[0].Notes.Text, StringComparison.Ordinal);
        Assert.Contains("# Follow up", imported.Slides[0].Notes.Text, StringComparison.Ordinal);
        Assert.Contains("Keep this line", imported.Slides[0].Notes.Text, StringComparison.Ordinal);
    }

    [Fact]
    public void PowerPointHtml_LoadPreservesPresenterNoteParagraphBreaks() {
        string html = """
            <main>
              <section class="officeimo-slide">
                <p>Notes slide</p>
                <pre class="officeimo-source-markdown"># Notes slide

            ### Notes
            First line

                Indented line
            Third line</pre>
              </section>
            </main>
            """;

        HtmlToPowerPointResult result = OfficeIMO.Html.HtmlConversionDocument.Parse(html).ConvertToPowerPointWithEvidence();
        using PowerPointDocument imported = result.Value;

        string expected = string.Join(Environment.NewLine, "First line", string.Empty, "    Indented line", "Third line");
        Assert.Equal(1, result.Notes);
        Assert.Equal(expected, imported.Slides[0].Notes.Text);
    }

    [Fact]
    public void PowerPointHtml_LoadPreservesNonPngImageMediaTypes() {
        string image = Convert.ToBase64String(OfficeTiffCodec.Encode(new OfficeRasterImage(1, 1, OfficeColor.White)));
        string html = $"""
            <main>
              <section class="officeimo-slide">
                <section class="officeimo-feature officeimo-images">
                  <ul class="officeimo-feature-list">
                    <li class="officeimo-feature-item">
                      <span class="officeimo-feature-label">Tiff marker</span>
                      <div class="officeimo-feature-meta">Size: 24pt x 24pt; Type: image/tif</div>
                      <img src="data:image/tif;base64,{image}" alt="Tiff marker" />
                    </li>
                  </ul>
                </section>
              </section>
            </main>
            """;

        HtmlToPowerPointResult result = OfficeIMO.Html.HtmlConversionDocument.Parse(html).ConvertToPowerPointWithEvidence();
        using PowerPointDocument imported = result.Value;
        PowerPointImage picture = Assert.Single(imported.Slides[0].Images);

        Assert.Equal(1, result.Pictures);
        Assert.Equal("image/tiff", picture.ContentType);
    }

    [Fact]
    public void OfficeHtmlDocumentShell_UsesSharedThemes() {
        string html = OfficeHtmlDocumentShell.WrapBody(
            "<main class=\"officeimo-document\"><p>Styled</p></main>",
            new OfficeHtmlDocumentOptions {
                Title = "Theme"
            }, OfficeHtmlStyle.TechnicalDocument);

        Assert.Contains("<title>Theme</title>", html, StringComparison.Ordinal);
        Assert.Contains("--officeimo-accent:#047857", html, StringComparison.Ordinal);
        Assert.Contains("--officeimo-font-heading:", html, StringComparison.Ordinal);
        Assert.Contains("@media print", html, StringComparison.Ordinal);
        Assert.Contains("@media screen and (max-width: 700px)", html, StringComparison.Ordinal);
        Assert.DoesNotContain("@media (max-width: 700px)", html, StringComparison.Ordinal);
        Assert.Contains("body.officeimo-html input", html, StringComparison.Ordinal);
        Assert.Contains("Styled", html, StringComparison.Ordinal);

        string githubCss = OfficeHtmlDocumentShell.GetThemeCss(OfficeHtmlStyle.GitHubLike);
        Assert.Contains("--officeimo-accent:#0969DA", githubCss, StringComparison.Ordinal);
        Assert.Throws<ArgumentOutOfRangeException>(() => OfficeHtmlDocumentShell.GetThemeCss((OfficeHtmlStyle)999));
    }
}
