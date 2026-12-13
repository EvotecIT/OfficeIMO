using OfficeIMO.Excel;
using OfficeIMO.Excel.Html;
using OfficeIMO.Html;
using OfficeIMO.Tests.Pdf;
using Xunit;

namespace OfficeIMO.Html.Tests;

public sealed class HtmlEditableLayoutExcelTests {
    [Fact]
    public void GenericArticlePicturesStayWithTheirCaptionsAfterReopen() {
        string image = "data:image/png;base64," + Convert.ToBase64String(PdfPngTestImages.CreateRgbPng(2, 2));
        string html = "<article><h1>Field report</h1><p>Opening paragraph</p>"
            + "<figure><img alt='First photograph' src='" + image + "' width='40' height='40'>"
            + "<figcaption>First photograph credit</figcaption></figure>"
            + "<p>Middle paragraph</p>"
            + "<figure><img alt='Second photograph' src='" + image + "' width='40' height='40'>"
            + "<figcaption>Second photograph credit</figcaption></figure>"
            + "<p>Closing paragraph</p></article>";

        HtmlToExcelResult result = HtmlConversionDocument.Parse(html)
            .ConvertToExcelWithEvidence(new HtmlExcelExportOptions { Mode = HtmlImportMode.Generic });
        using var artifact = new MemoryStream();
        using (ExcelDocument workbook = result.Value) workbook.Save(artifact);
        using ExcelDocument reopened = ExcelDocument.Load(new MemoryStream(artifact.ToArray()));
        ExcelSheet sheet = Assert.Single(reopened.Sheets);
        ExcelImage[] pictures = sheet.Images.ToArray();
        Assert.Equal(2, pictures.Length);
        int openingRow = Assert.NotNull(FindCellText(sheet, "Opening paragraph")).Row;
        int firstCaptionRow = Assert.NotNull(FindCellText(sheet, "First photograph credit")).Row;
        int middleRow = Assert.NotNull(FindCellText(sheet, "Middle paragraph")).Row;
        int secondCaptionRow = Assert.NotNull(FindCellText(sheet, "Second photograph credit")).Row;
        int closingRow = Assert.NotNull(FindCellText(sheet, "Closing paragraph")).Row;
        Assert.True(openingRow < pictures[0].RowIndex && pictures[0].RowIndex < firstCaptionRow);
        Assert.True(firstCaptionRow < middleRow && middleRow < pictures[1].RowIndex);
        Assert.True(pictures[1].RowIndex < secondCaptionRow && secondCaptionRow < closingRow);
        Assert.True(sheet.Cell(firstCaptionRow, 1).GetStyle().WrapText);
        Assert.True(sheet.Cell(middleRow, 1).GetStyle().WrapText);
    }

    [Fact]
    public void GenericInlinePicturesDoNotMoveBeforeEarlierText() {
        string image = "data:image/png;base64," + Convert.ToBase64String(PdfPngTestImages.CreateRgbPng(2, 2));
        string html = "<p>Text before <img src='" + image + "'> text after</p>"
            + "<p><img src='" + image + "'>Leading picture credit</p>";

        HtmlToExcelResult result = HtmlConversionDocument.Parse(html)
            .ConvertToExcelWithEvidence(new HtmlExcelExportOptions { Mode = HtmlImportMode.Generic });
        using ExcelDocument workbook = result.Value;
        ExcelSheet sheet = Assert.Single(workbook.Sheets);
        ExcelImage[] pictures = sheet.Images.ToArray();
        Assert.Equal(2, pictures.Length);
        int firstTextRow = Assert.NotNull(FindCellText(sheet, "Text before")).Row;
        int creditRow = Assert.NotNull(FindCellText(sheet, "Leading picture credit")).Row;
        Assert.True(firstTextRow < pictures[0].RowIndex);
        Assert.True(pictures[1].RowIndex < creditRow);
        Assert.Contains(result.Report.NativeDiagnostics, diagnostic =>
            diagnostic.Code == HtmlConversionDiagnosticCodes.ContentApproximated
            && diagnostic.Detail?.Contains("placement=text-before-image", StringComparison.Ordinal) == true);
    }

    [Fact]
    public void GenericImageSpacingDoesNotConsumeTheTextCellLimit() {
        string image = "data:image/png;base64," + Convert.ToBase64String(PdfPngTestImages.CreateRgbPng(2, 2));
        string html = "<p>Before picture</p><img src='" + image
            + "' width='200' height='200'><p>After picture</p>";

        HtmlToExcelResult result = HtmlConversionDocument.Parse(html)
            .ConvertToExcelWithEvidence(new HtmlExcelExportOptions { Mode = HtmlImportMode.Generic, Limits = { MaxTableCells = 3 } });
        using ExcelDocument workbook = result.Value;
        ExcelSheet sheet = Assert.Single(workbook.Sheets);
        ExcelImage picture = Assert.Single(sheet.Images);
        int beforeRow = Assert.NotNull(FindCellText(sheet, "Before picture")).Row;
        int afterRow = Assert.NotNull(FindCellText(sheet, "After picture")).Row;
        Assert.True(beforeRow < picture.RowIndex && picture.RowIndex < afterRow);
    }

    [Fact]
    public void LaterListPictureDoesNotPrecedeEarlierListText() {
        string image = "data:image/png;base64," + Convert.ToBase64String(PdfPngTestImages.CreateRgbPng(2, 2));
        string html = "<ul><li>First item</li><li><img src='" + image + "'>Second item</li></ul>";

        HtmlToExcelResult result = HtmlConversionDocument.Parse(html)
            .ConvertToExcelWithEvidence(new HtmlExcelExportOptions { Mode = HtmlImportMode.Generic });
        using ExcelDocument workbook = result.Value;
        ExcelSheet sheet = Assert.Single(workbook.Sheets);
        int listRow = Assert.NotNull(FindCellText(sheet, "First item")).Row;
        ExcelImage picture = Assert.Single(sheet.Images);
        Assert.True(listRow < picture.RowIndex);
        Assert.Contains(result.Report.NativeDiagnostics, diagnostic =>
            diagnostic.Code == HtmlConversionDiagnosticCodes.ContentApproximated
            && diagnostic.Detail?.Contains("nested-image-after-aggregate-text", StringComparison.Ordinal) == true);
    }

    [Fact]
    public void ImageOnlySectionPrecedesLaterNarrativeWhenTablesArePresent() {
        string image = "data:image/png;base64," + Convert.ToBase64String(PdfPngTestImages.CreateRgbPng(2, 2));
        string html = "<section><img src='" + image + "' width='40' height='40'></section>"
            + "<section><p>Later narrative</p></section>"
            + "<table><tr><td>Table data</td></tr></table>";

        HtmlToExcelResult result = HtmlConversionDocument.Parse(html)
            .ConvertToExcelWithEvidence(new HtmlExcelExportOptions { Mode = HtmlImportMode.Generic });
        using ExcelDocument workbook = result.Value;
        ExcelSheet narrative = Assert.Single(workbook.Sheets, sheet => sheet.Name == "Imported");
        ExcelImage picture = Assert.Single(narrative.Images);
        int textRow = Assert.NotNull(FindCellText(narrative, "Later narrative")).Row;
        Assert.True(picture.RowIndex < textRow);
    }

    [Fact]
    public void ExplicitGenericModeProjectsRegionsInsideSemanticLookingSheetClasses() {
        const string html = "<section class='officeimo-sheet'><h1>Generic sheet</h1>" +
            "<div style='position:absolute;width:140px;height:40px'>Generic region</div></section>";

        HtmlToExcelResult result = HtmlConversionDocument.Parse(html)
            .ConvertToExcelWithEvidence(new HtmlExcelExportOptions { Mode = HtmlImportMode.Generic });
        using ExcelDocument workbook = result.Value;

        Assert.Contains(workbook.Sheets, sheet => ContainsCellText(sheet, "Generic region"));
        Assert.Contains(result.Report.Diagnostics, diagnostic =>
            diagnostic.Code == HtmlEditableLayoutDiagnosticCodes.RegionProjected);
    }

    [Fact]
    public void RegionsFromTableLimitedSheetsDoNotMoveOntoNarrativeSheets() {
        const string html = "<p>Narrative retained</p>" +
            "<table><caption>First</caption><tr><td>First table</td></tr></table>" +
            "<table><caption>Second</caption><tr><td>Second table" +
            "<div style='display:grid;width:140px;height:40px'>Limited layout</div></td></tr></table>";
        HtmlImportLimits limits = new HtmlImportLimits();
        limits.MaxTables = 1;
        limits.MaxSemanticContainers = 2;

        HtmlToExcelResult result = HtmlConversionDocument.Parse(html)
            .ConvertToExcelWithEvidence(new HtmlExcelExportOptions { Mode = HtmlImportMode.Generic, Limits = limits });
        using ExcelDocument workbook = result.Value;

        Assert.Equal(2, workbook.Sheets.Count);
        Assert.DoesNotContain(workbook.Sheets, sheet => ContainsCellText(sheet, "Limited layout"));
        Assert.Contains(result.Report.Diagnostics, diagnostic =>
            diagnostic.Message.Contains("owning worksheet was not created", StringComparison.Ordinal));
    }

    [Fact]
    public void TableUnownedRegionsReceiveANarrativeWorksheet() {
        const string html = "<table><caption>Data</caption><tr><td>Table value</td></tr></table>" +
            "<div style='position:absolute;width:140px;height:40px'>Narrative layout</div>";

        HtmlToExcelResult result = HtmlConversionDocument.Parse(html)
            .ConvertToExcelWithEvidence(new HtmlExcelExportOptions { Mode = HtmlImportMode.Generic });
        using ExcelDocument workbook = result.Value;

        Assert.Equal(2, workbook.Sheets.Count);
        Assert.Equal("Imported", workbook.Sheets[1].Name);
        Assert.True(ContainsCellText(workbook.Sheets[1], "Narrative layout"));
        Assert.DoesNotContain(result.Report.Diagnostics, diagnostic =>
            diagnostic.Message.Contains("owning worksheet was not created", StringComparison.Ordinal));
    }

    [Fact]
    public void EmptyNarrativeSheetDoesNotReserveTheA1Sentinel() {
        const string html = "<table><tr><td>Table value</td></tr></table>"
            + "<div style='position:absolute;left:-48px;top:-48px;width:32px;height:10px'>Origin</div>";

        HtmlToExcelResult result = HtmlConversionDocument.Parse(html)
            .ConvertToExcelWithEvidence(new HtmlExcelExportOptions { Mode = HtmlImportMode.Generic });
        using ExcelDocument workbook = result.Value;
        Assert.Equal(2, workbook.Sheets.Count);
        ExcelSheet sheet = workbook.Sheets[1];

        Assert.True(sheet.TryGetCellText(1, 1, out string text));
        Assert.Equal("Origin", text);
        Assert.DoesNotContain(result.Report.Diagnostics, diagnostic =>
            diagnostic.Message.Contains("next non-overlapping cell anchor", StringComparison.Ordinal));
    }

    [Fact]
    public void RegionsInsideLaterRootTablesUseTheirOwningWorksheets() {
        const string html = "<table style='height:800px'><caption>First</caption><tr><td>One<div style='display:grid;width:140px;height:40px'>First layout</div></td></tr></table>" +
            "<table><caption>Second</caption><tr><td>Two<div style='display:grid;width:140px;height:40px'>Second layout</div></td></tr></table>";

        HtmlToExcelResult result = HtmlConversionDocument.Parse(html)
            .ConvertToExcelWithEvidence(new HtmlExcelExportOptions { Mode = HtmlImportMode.Generic });
        using ExcelDocument workbook = result.Value;

        Assert.Equal(2, workbook.Sheets.Count);
        Assert.True(ContainsCellText(workbook.Sheets[0], "First layout"));
        Assert.False(ContainsCellText(workbook.Sheets[0], "Second layout"));
        Assert.True(ContainsCellText(workbook.Sheets[1], "Second layout"));
        Assert.InRange(FindCellText(workbook.Sheets[1], "Second layout")!.Value.Row, 1, 10);
    }

    [Fact]
    public void PositionedAndGridRegionsReopenAsEditableCellAnchors() {
        string image = "data:image/png;base64," + Convert.ToBase64String(PdfPngTestImages.CreateRgbPng(4, 3));
        string html = "<style>" +
            ".positioned{position:absolute;left:32px;top:200px;width:240px;height:72px;background-color:#dbeafe;" +
            "background-image:url('" + image + "'),url('" + image + "');background-repeat:no-repeat;background-size:18px 18px;" +
            "background-position:left top,right bottom;box-shadow:2px 2px 4px #555}" +
            ".grid{display:grid;grid-template-columns:1fr 1fr;width:300px;height:80px;background:#fef3c7}" +
            "</style><div class='positioned'>Editable positioned<img src='" + image + "' style='opacity:.4;width:24px;height:18px'></div>" +
            "<div class='grid'>Grid A Grid B</div>";
        HtmlToExcelResult result = HtmlConversionDocument.Parse(html)
            .ConvertToExcelWithEvidence(new HtmlExcelExportOptions { Mode = HtmlImportMode.Generic });
        using var stream = new MemoryStream();
        result.Value.Save(stream);
        result.Value.Dispose();

        using ExcelDocument reopened = ExcelDocument.Load(
            new MemoryStream(stream.ToArray()),
            new ExcelLoadOptions { AccessMode = OfficeIMO.DocumentAccessMode.ReadOnly });
        ExcelSheet sheet = Assert.Single(reopened.Sheets);

        Assert.True(sheet.TryGetCellText(13, 2, out string positioned));
        Assert.Equal("Editable positioned", positioned);
        Assert.Equal("DBEAFE", sheet.Cell(13, 2).GetStyle().FillColorHex);
        Assert.True(sheet.TryGetCellText(3, 1, out string grid));
        Assert.Equal("Grid A Grid B", grid);
        Assert.Equal("FEF3C7", sheet.Cell(3, 1).GetStyle().FillColorHex);
        Assert.Contains(sheet.GetMergedRanges(), range => range.A1Range == "B13:E16");
        Assert.Contains(sheet.GetMergedRanges(), range => range.A1Range == "A3:E6");
        Assert.Single(sheet.Images);
        Assert.Contains(sheet.Images, drawing => drawing.TransparencyPercent == 60);
        Assert.Contains(result.Report.Diagnostics, diagnostic =>
            diagnostic.Code == HtmlEditableLayoutDiagnosticCodes.BackgroundLayersFlattened);
        Assert.Contains(result.Report.Diagnostics, diagnostic =>
            diagnostic.Code == HtmlEditableLayoutDiagnosticCodes.RegionProjected);
        Assert.Contains(result.Report.Diagnostics, diagnostic =>
            diagnostic.Code == HtmlEditableLayoutDiagnosticCodes.EffectUnsupported);
        Assert.True(result.Succeeded);
    }

    [Fact]
    public void ExtremeRegionAndPictureGeometryUsesBoundedNativeFallbacks() {
        string image = "data:image/png;base64," + Convert.ToBase64String(PdfPngTestImages.CreateRgbPng(2, 2));
        string html = "<div style='position:absolute;left:1000000000000000px;top:1000000000000000px;" +
            "width:1000000000000000px;height:1000000000000000px'>Bounded" +
            "<img src='" + image + "' style='position:absolute;left:0;top:0;width:12px;height:12px'></div>";
        HtmlImportLimits limits = new HtmlImportLimits();
        limits.MaxAbsoluteGeometry = 640D;

        HtmlToExcelResult result = HtmlConversionDocument.Parse(html)
            .ConvertToExcelWithEvidence(new HtmlExcelExportOptions { Mode = HtmlImportMode.Generic, Limits = limits });
        using ExcelDocument workbook = result.Value;
        ExcelSheet sheet = Assert.Single(workbook.Sheets);

        Assert.True(ContainsCellText(sheet, "Bounded"));
        ExcelImage picture = Assert.Single(sheet.Images);
        Assert.InRange(picture.Width.ToPixels(), 1, 12);
        Assert.InRange(picture.Height.ToPixels(), 1, 12);
        Assert.Contains(result.Report.NativeDiagnostics, diagnostic =>
            diagnostic.Code == HtmlConversionDiagnosticCodes.SemanticValueInvalid
            && diagnostic.Source != null
            && diagnostic.Source.Contains("editable layout region width", StringComparison.Ordinal));
    }

    [Fact]
    public void NegativeRegionCoordinatesAreClampedWithStableDiagnostic() {
        const string html = "<div style='position:absolute;left:-128px;top:-40px;width:128px;height:40px'>Clamped anchor</div>";

        HtmlToExcelResult result = HtmlConversionDocument.Parse(html)
            .ConvertToExcelWithEvidence(new HtmlExcelExportOptions { Mode = HtmlImportMode.Generic });
        using ExcelDocument workbook = result.Value;
        ExcelSheet sheet = Assert.Single(workbook.Sheets);

        Assert.True(FindCellText(sheet, "Clamped anchor").HasValue);
        Assert.Contains(result.Report.NativeDiagnostics, diagnostic =>
            diagnostic.Code == HtmlEditableLayoutDiagnosticCodes.PlacementSimplified
            && diagnostic.Detail != null
            && diagnostic.Detail.Contains("minimumColumn=1", StringComparison.Ordinal));
    }

    [Fact]
    public void ProjectedRegionCannotReintroducePolicyRejectedSemanticHyperlinks() {
        const string html = "<a href='javascript:alert(1)'>Unsafe link</a>"
            + "<div style='position:absolute;left:120px;top:80px;width:128px;height:40px'>Projected</div>";
        HtmlConversionDocument document = HtmlConversionDocument.Parse(
            html,
            new HtmlConversionDocumentOptions { UrlPolicy = HtmlUrlPolicy.CreateWebOnlyProfile() });

        HtmlToExcelResult result = document.ConvertToExcelWithEvidence(
            new HtmlExcelExportOptions { Mode = HtmlImportMode.Generic });
        using ExcelDocument workbook = result.Value;

        Assert.Empty(Assert.Single(workbook.Sheets).GetHyperlinks());
    }

    [Fact]
    public void OverlappingRegionsMoveToDistinctNonOverlappingCellAnchors() {
        string image = "data:image/png;base64," + Convert.ToBase64String(PdfPngTestImages.CreateRgbPng(2, 2));
        string html = "<div style='position:absolute;left:32px;top:200px;width:240px;height:72px'>First region" +
            "<img alt='First picture' src='" + image + "' style='width:12px;height:12px'></div>" +
            "<div style='position:absolute;left:32px;top:200px;width:240px;height:72px'>Second region" +
            "<img alt='Second picture' src='" + image + "' style='width:12px;height:12px'></div>";
        HtmlToExcelResult result = HtmlConversionDocument.Parse(html)
            .ConvertToExcelWithEvidence(new HtmlExcelExportOptions { Mode = HtmlImportMode.Generic });
        using ExcelDocument workbook = result.Value;
        ExcelSheet sheet = Assert.Single(workbook.Sheets);

        Assert.True(sheet.TryGetCellText(13, 2, out string first));
        Assert.True(sheet.TryGetCellText(18, 2, out string second));
        Assert.Equal("First region", first);
        Assert.Equal("Second region", second);
        Assert.Contains(sheet.GetMergedRanges(), range => range.A1Range == "B13:E16");
        Assert.Contains(sheet.GetMergedRanges(), range => range.A1Range == "B18:E21");
        ExcelImage[] images = sheet.Images.ToArray();
        Assert.Equal(2, images.Length);
        ExcelImage firstImage = images[0];
        ExcelImage secondImage = images[1];
        Assert.True(firstImage.TryGetAbsoluteAnchorBounds(out _, out OfficeIMO.OfficeLength firstY, out _, out _));
        Assert.True(secondImage.TryGetAbsoluteAnchorBounds(out _, out OfficeIMO.OfficeLength secondY, out _, out _));
        Assert.True(secondY.ToPixels() >= firstY.ToPixels() + 80D);
        Assert.Contains(result.Report.Diagnostics, diagnostic =>
            diagnostic.Code == HtmlEditableLayoutDiagnosticCodes.PlacementSimplified);
    }

    [Fact]
    public void SemanticPicturesBlockProjectedCellAnchors() {
        string image = "data:image/png;base64," + Convert.ToBase64String(PdfPngTestImages.CreateRgbPng(2, 2));
        string html = "<img src='" + image + "' style='width:200px;height:80px'>" +
            "<div style='position:absolute;left:128px;top:0;width:64px;height:20px'>After semantic picture</div>";
        HtmlToExcelResult result = HtmlConversionDocument.Parse(html)
            .ConvertToExcelWithEvidence(new HtmlExcelExportOptions { Mode = HtmlImportMode.Generic });
        using ExcelDocument workbook = result.Value;
        ExcelSheet sheet = Assert.Single(workbook.Sheets);

        (int Row, int Column)? moved = FindCellText(sheet, "After semantic picture");
        Assert.True(moved.HasValue);
        Assert.Equal(3, moved.Value.Column);
        Assert.True(moved.Value.Row > 1);
        Assert.Contains(result.Report.Diagnostics, diagnostic =>
            diagnostic.Code == HtmlEditableLayoutDiagnosticCodes.PlacementSimplified);
    }

    [Theory]
    [InlineData(200D, 80D, 128D, 0D, 3, 1)]
    [InlineData(64D, 20.5D, 128D, 20D, 3, 2)]
    [InlineData(64.5D, 20D, 192D, 0D, 4, 1)]
    public void AbsoluteRegionPicturesBlockLaterCellAnchors(double width, double height,
        double followingLeft, double followingTop, int expectedColumn, int firstOccupiedRow) {
        string image = "data:image/png;base64," + Convert.ToBase64String(PdfPngTestImages.CreateRgbPng(2, 2));
        string html = "<div style='position:absolute;z-index:-1;left:0;top:0;width:64px;height:20px'>First" +
            FormattableString.Invariant($"<img src='{image}' style='position:absolute;left:128px;top:0;width:{width}px;height:{height}px'></div>") +
            FormattableString.Invariant($"<div style='position:absolute;left:{followingLeft}px;top:{followingTop}px;width:64px;height:20px'>After absolute picture</div>");
        HtmlToExcelResult result = HtmlConversionDocument.Parse(html)
            .ConvertToExcelWithEvidence(new HtmlExcelExportOptions { Mode = HtmlImportMode.Generic });
        using ExcelDocument workbook = result.Value;
        ExcelSheet sheet = Assert.Single(workbook.Sheets);

        (int Row, int Column)? moved = FindCellText(sheet, "After absolute picture");
        Assert.True(moved.HasValue);
        Assert.Equal(expectedColumn, moved.Value.Column);
        Assert.True(moved.Value.Row > firstOccupiedRow);
        Assert.Contains(sheet.Images, drawing => drawing.HasAbsoluteAnchor);
        Assert.Contains(result.Report.Diagnostics, diagnostic =>
            diagnostic.Code == HtmlEditableLayoutDiagnosticCodes.PlacementSimplified);
    }

    [Fact]
    public void LayoutPicturesRespectSharedImageAndShapeBudgets() {
        string image = "data:image/png;base64," + Convert.ToBase64String(PdfPngTestImages.CreateRgbPng(2, 2));
        string html = "<div style='position:absolute;top:120px;width:120px;height:60px'>Budgeted region"
            + "<img src='" + image + "' style='width:12px;height:12px'><img src='" + image
            + "' style='width:12px;height:12px'></div>";
        HtmlImportLimits limits = new HtmlImportLimits();
        limits.MaxImages = 1;
        limits.MaxShapes = 1;

        HtmlToExcelResult result = HtmlConversionDocument.Parse(html)
            .ConvertToExcelWithEvidence(new HtmlExcelExportOptions { Mode = HtmlImportMode.Generic, Limits = limits });
        using ExcelDocument workbook = result.Value;

        Assert.Single(Assert.Single(workbook.Sheets).Images);
        Assert.Contains(result.Report.Diagnostics, diagnostic =>
            diagnostic.Code == HtmlConversionDiagnosticCodes.TargetLimitExceeded);
    }

    private static bool ContainsCellText(ExcelSheet sheet, string expected) {
        return FindCellText(sheet, expected).HasValue;
    }

    private static (int Row, int Column)? FindCellText(ExcelSheet sheet, string expected) {
        string normalizedExpected = string.Concat(expected.Where(character => !char.IsWhiteSpace(character)));
        for (int row = 1; row <= 30; row++) {
            for (int column = 1; column <= 10; column++) {
                if (sheet.TryGetCellText(row, column, out string value)
                    && string.Concat(value.Where(character => !char.IsWhiteSpace(character)))
                        .Contains(normalizedExpected, StringComparison.Ordinal)) return (row, column);
            }
        }
        return null;
    }
}
