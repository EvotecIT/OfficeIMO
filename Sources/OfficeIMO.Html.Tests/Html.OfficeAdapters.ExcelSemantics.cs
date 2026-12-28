using OfficeIMO.Excel;
using OfficeIMO.Excel.Html;
using OfficeIMO.Html;
using Xunit;
using AngleSharp.Html.Parser;

namespace OfficeIMO.Tests;

public class HtmlOfficeAdaptersExcelSemantics {
    [Fact]
    public void ExcelHtml_HeaderModeMakesHeaderIntentExplicit() {
        using ExcelDocument workbook = ExcelDocument.Create(new MemoryStream());
        ExcelSheet sheet = workbook.AddSheet("Data");
        sheet.Cell(1, 1).Value("Not a header");
        sheet.Cell(2, 1).Value("Second row");
        sheet.Cell(1, 2).Value(12);

        string plainHtml = workbook.ToHtml(new ExcelHtmlExportOptions { HeaderMode = ExcelHtmlHeaderMode.None });
        string headerHtml = workbook.ToHtml();

        Assert.Contains("<thead><tr><th data-officeimo-cell=\"A1\" scope=\"col\"", headerHtml, StringComparison.Ordinal);
        Assert.Contains("<tbody><tr><td data-officeimo-cell=\"A1\"", plainHtml, StringComparison.Ordinal);
        Assert.DoesNotContain("<thead>", plainHtml, StringComparison.Ordinal);
        var parsed = new HtmlParser().ParseDocument(headerHtml);
        string textStyle = parsed.QuerySelector("[data-officeimo-cell=A1]")!.GetAttribute("style")!;
        string numberStyle = parsed.QuerySelector("[data-officeimo-cell=B1]")!.GetAttribute("style")!;
        Assert.Contains("font-weight:normal", textStyle);
        Assert.Contains("text-align:left", textStyle);
        Assert.Contains("text-align:right", numberStyle);
    }

    [Fact]
    public void ExcelHtml_RoundTripsDateFormattedSerialAsDateTime() {
        DateTime expected = new(2026, 7, 11, 14, 15, 16, DateTimeKind.Unspecified);
        using ExcelDocument workbook = ExcelDocument.Create(new MemoryStream());
        ExcelSheet sheet = workbook.AddSheet("Dates");
        sheet.Cell(1, 1).Value("When");
        sheet.Cell(2, 1).Value(expected);

        string html = workbook.ToHtml();
        HtmlToExcelResult result = OfficeIMO.Html.HtmlConversionDocument.Parse(html).ConvertToExcelWithEvidence();
        using ExcelDocument imported = result.Value;
        ExcelSheet importedSheet = Assert.Single(imported.Sheets);

        Assert.Contains("data-officeimo-value-kind=\"date-time\" data-officeimo-value=\"2026-07-11T14:15:16.0000000\"", html, StringComparison.Ordinal);
        Assert.True(importedSheet.TryGetCellValueSnapshot(2, 1, out ExcelNativeCellValueInfo? snapshot));
        Assert.Equal(ExcelCellValueKind.DateTime, snapshot!.Kind);
        Assert.Equal(expected, snapshot.DateTimeValue);
        Assert.True(importedSheet.Cell(2, 1).GetStyle().IsDateLike);
        Assert.Empty(result.Report.Diagnostics);
    }

    [Fact]
    public void ExcelHtml_TableCellLimitRejectsOversizedSpanWithoutAllocation() {
        const string html = """
            <section class="officeimo-sheet" data-officeimo-sheet="Limited">
              <table><tr><td rowspan="50000" colspan="16000">Value</td></tr></table>
            </section>
            """;

        HtmlToExcelResult result = OfficeIMO.Html.HtmlConversionDocument.Parse(html).ConvertToExcelWithEvidence(new HtmlExcelExportOptions { Limits = { MaxTableCells = 4 } });
        using ExcelDocument workbook = result.Value;

        Assert.Contains(result.Report.Diagnostics, diagnostic => diagnostic.Code == HtmlConversionDiagnosticCodes.TargetLimitExceeded);
        Assert.Empty(Assert.Single(workbook.Sheets).GetMergedRanges());
    }

    [Fact]
    public void ExcelHtml_GenericFormattingUsesBoundedGridPlacement() {
        const string html = """
            <table><tr><td colspan="2147483647"><strong>First</strong></td><td>Second</td></tr></table>
            """;

        HtmlToExcelResult result = OfficeIMO.Html.HtmlConversionDocument.Parse(html).ConvertToExcelWithEvidence(
            new HtmlExcelExportOptions { Mode = HtmlImportMode.Generic, Limits = { MaxTableCells = 4 } });
        using ExcelDocument workbook = result.Value;

        ExcelSheet sheet = Assert.Single(workbook.Sheets);
        Assert.True(sheet.TryGetCellValueSnapshot(1, 1, out ExcelNativeCellValueInfo? first));
        Assert.Equal("First", first!.Text);
        Assert.Equal("Second", sheet.Cell(1, 2).GetValue<string>());
        Assert.Equal(2, result.Cells);
        Assert.Empty(sheet.GetMergedRanges());
        Assert.Contains(result.Report.Diagnostics,
            diagnostic => diagnostic.Code == HtmlConversionDiagnosticCodes.TableSpanInvalid);
    }

    [Fact]
    public void ExcelHtml_TwoCellImageFallsBackBeforeEnumeratingAnOversizedAnchor() {
        const string png = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNg+P//HwAF/gL9HjcXBgAAAABJRU5ErkJggg==";
        string html = "<section class='officeimo-sheet' data-officeimo-sheet='Images'><table><tr><td>A</td></tr></table>"
            + "<section class='officeimo-images'><ul><li data-officeimo-anchor='twoCell' data-officeimo-row='1' data-officeimo-column='1' "
            + "data-officeimo-to-row='1048576' data-officeimo-to-column='16384'><span class='officeimo-feature-label'>Huge</span>"
            + "<img src='data:image/png;base64," + png + "'></li></ul></section></section>";

        HtmlToExcelResult result = HtmlConversionDocument.Parse(html).ConvertToExcelWithEvidence(
            new HtmlExcelExportOptions { Limits = { MaxTableCells = 4 } });
        using ExcelDocument workbook = result.Value;
        ExcelImage image = Assert.Single(Assert.Single(workbook.Sheets).Images);

        Assert.False(image.HasTwoCellAnchor);
        Assert.Contains(result.Report.Diagnostics, diagnostic =>
            diagnostic.Message.Contains("two-cell anchor", StringComparison.OrdinalIgnoreCase));
    }

    [Fact]
    public void ExcelHtml_SvgIdNamespacingRewritesIdsAndReferencesInOnePass() {
        System.Reflection.MethodInfo method = typeof(ExcelHtmlConverterExtensions).GetMethod(
            "NamespaceSvgIds", System.Reflection.BindingFlags.NonPublic | System.Reflection.BindingFlags.Static)!;
        const string svg = "<svg><defs><linearGradient id=\"g\"/><clipPath id='c'/></defs><rect fill=\"url(#g)\" clip-path=\"url(#c)\"/><use href=\"#g\" xlink:href='#c'/></svg>";

        string namespaced = (string)method.Invoke(null, new object[] { svg, "sheet-" })!;

        Assert.Contains("id=\"sheet-g\"", namespaced, StringComparison.Ordinal);
        Assert.Contains("id='sheet-c'", namespaced, StringComparison.Ordinal);
        Assert.Contains("url(#sheet-g)", namespaced, StringComparison.Ordinal);
        Assert.Contains("url(#sheet-c)", namespaced, StringComparison.Ordinal);
        Assert.Contains("href=\"#sheet-g\"", namespaced, StringComparison.Ordinal);
        Assert.Contains("xlink:href='#sheet-c'", namespaced, StringComparison.Ordinal);
    }

    [Fact]
    public void ExcelWaterfallChartsSurviveTheSemanticRoundTrip() {
        using var workbook = OfficeIMO.Excel.ExcelDocument.Create();
        workbook.AddSheet("Steps").AddChart(OfficeChartType.Waterfall, new OfficeChartData(new[] { "Start", "Costs", "End" }, new[] { new OfficeSeries("Amount", new[] { 90D, -40D, 50D }) { Totals = new[] { 0, 2 } }, new OfficeSeries("Plan", new[] { 80D, -30D, 50D }) }));

        HtmlToExcelResult result = OfficeIMO.Html.HtmlConversionDocument.Parse(workbook.ToHtml()).ConvertToExcelWithEvidence();

        using OfficeIMO.Excel.ExcelDocument imported = result.RequireValue();
        OfficeIMO.Excel.ExcelChart chart = Assert.Single(imported.Sheets.SelectMany(sheet => sheet.Charts));
        Assert.Equal(OfficeChartType.Waterfall, chart.ChartType);
        Assert.Equal(new[] { new[] { 0, 2 }, Array.Empty<int>() }, chart.WaterfallTotals);
    }

    // The table holds the values of the file, not the bins, shares and quartiles that the picture shows.
    [Theory]
    [InlineData(OfficeChartType.Funnel)]
    [InlineData(OfficeChartType.Histogram)]
    [InlineData(OfficeChartType.Pareto)]
    [InlineData(OfficeChartType.BoxWhisker)]
    public void ExcelStatisticalChartsSurviveTheSemanticRoundTrip(OfficeChartType type) {
        using var workbook = OfficeIMO.Excel.ExcelDocument.Create();
        workbook.AddSheet("Marks").AddChart(type, new OfficeChartData(new[] { "A", "B", "C" }, new[] { new OfficeSeries("Amount", new[] { 20D, 50D, 30D }) }));
        string html = workbook.ToHtml();

        HtmlToExcelResult result = OfficeIMO.Html.HtmlConversionDocument.Parse(html).ConvertToExcelWithEvidence();

        Assert.Contains("<svg", html);
        using OfficeIMO.Excel.ExcelDocument imported = result.RequireValue();
        OfficeIMO.Excel.ExcelChart chart = Assert.Single(imported.Sheets.SelectMany(sheet => sheet.Charts));
        Assert.Equal(type, chart.ChartType);
        Assert.True(chart.TryGetOfficeSnapshot(out OfficeChartSnapshot snapshot));
        Assert.Equal(new[] { 20D, 50D, 30D }, Assert.Single(snapshot.Data.Series).Values);
    }
}
