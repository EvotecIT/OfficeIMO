using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.Drawing;
using OfficeIMO.Excel;
using Xunit;
using A = DocumentFormat.OpenXml.Drawing;
using C = DocumentFormat.OpenXml.Drawing.Charts;
using S = DocumentFormat.OpenXml.Spreadsheet;

namespace OfficeIMO.Tests;

/// <summary>Pins how worksheet charts hand empty cells, hidden cells and automatic titles to the shared renderer.</summary>
public sealed class ExcelChartPlotSemanticsTests {
    [Fact]
    public void SnapshotKeepsEmptyValueCellsMissing() {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = Sheet(document);
        ExcelChart chart = sheet.AddChart(OfficeChartType.Line, "A1:B4", new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 4 });

        Assert.True(chart.TryGetSnapshot(out ExcelChartInfo snapshot));

        Assert.Equal(new[] { 120D, double.NaN, 160D }, snapshot.Data.Series.Single().Values);
    }

    [Fact]
    public void SnapshotTitlesASingleSeriesChartWithItsSeriesName() {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = Sheet(document);
        ExcelChart chart = sheet.AddChart(OfficeChartType.ColumnClustered, "A1:B4",
            new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 4 });
        using ExcelDocument edited = EditChart(document, chartSpace => {
            C.Chart native = chartSpace.GetFirstChild<C.Chart>()!;
            native.GetFirstChild<C.Title>()?.Remove();
            native.PrependChild(new C.Title(new C.Overlay { Val = false }));
            native.GetFirstChild<C.AutoTitleDeleted>()!.Val = false;
        });
        chart = Assert.Single(edited.Sheets[0].Charts);

        Assert.True(chart.TryGetSnapshot(out ExcelChartInfo snapshot));

        Assert.Equal("Actual", snapshot.Title);
    }

    [Fact]
    public void AutomaticTitleUsesTheCurrentSeriesNameCell() {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = Sheet(document);
        ExcelChart chart = sheet.AddChart(OfficeChartType.ColumnClustered, "A1:B4",
            new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 4 });
        using ExcelDocument edited = EditChart(document, chartSpace => {
            C.Chart native = chartSpace.GetFirstChild<C.Chart>()!;
            native.PrependChild(new C.Title(new C.Overlay { Val = false }));
            native.GetFirstChild<C.AutoTitleDeleted>()!.Val = false;
        });
        sheet = edited.Sheets[0];
        chart = Assert.Single(sheet.Charts);
        sheet.Cell(1, 2).Value("Forecast");

        Assert.True(chart.TryGetSnapshot(out ExcelChartInfo snapshot));

        Assert.Equal("Forecast", snapshot.Title);
    }

    [Fact]
    public void SnapshotKeepsEmptyCellsMissingInRowsWaitingForTheWriter() {
        var table = new System.Data.DataTable();
        table.Columns.Add("Month", typeof(object));
        table.Columns.Add("Actual", typeof(object));
        table.Rows.Add("Jan", 120);
        table.Rows.Add("Feb", null);
        table.Rows.Add("Mar", 160);
        using ExcelDocument document = ExcelDocument.Create(new MemoryStream());
        ExcelSheet sheet = document.AddSheet("Data");
        sheet.AddTable(table, new ExcelTableOptions { Name = "Scores", AutoFit = false }, row: 1, column: 1);
        ExcelChart chart = sheet.AddChart(OfficeChartType.Line, "A1:B4", new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 4 });

        // The rows still wait for the writer, so the chart data comes from the deferred reader.
        Assert.True(document.HasUnmaterializedDirectDataSetRows);
        Assert.True(chart.TryGetSnapshot(out ExcelChartInfo snapshot));

        Assert.Equal(new[] { 120D, double.NaN, 160D }, snapshot.Data.Series.Single().Values);
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void SnapshotLeavesOutHiddenRowsWhenThePlotShowsVisibleCellsOnly(bool visibleOnly) {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = Sheet(document);
        sheet.Cell(3, 2).Value(140);
        sheet.RowHidden(3, true);
        ExcelChart chart = sheet.AddChart(OfficeChartType.Line, "A1:B4", new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 4 });
        using ExcelDocument edited = EditChart(document, chartSpace =>
            chartSpace.GetFirstChild<C.Chart>()!.PlotVisibleOnly!.Val = visibleOnly);
        chart = Assert.Single(edited.Sheets[0].Charts);

        Assert.True(chart.TryGetSnapshot(out ExcelChartInfo snapshot));

        Assert.Equal(visibleOnly ? new[] { "Jan", "Mar" } : new[] { "Jan", "Feb", "Mar" }, snapshot.Data.Categories);
        Assert.Equal(visibleOnly ? new[] { 120D, 160D } : new[] { 120D, 140D, 160D }, snapshot.Data.Series.Single().Values);
    }

    [Fact]
    public void SnapshotLeavesOutHiddenCellsOfEachSeriesRangeAsExcelDoes() {
        // Excel 16 closes the gap in each range on its own: the first series loses Feb, the second
        // keeps its four values, and the fourth category has no label.
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Data");
        string[] months = { "Jan", "Feb", "Mar", "Apr" };
        for (int index = 0; index < months.Length; index++) {
            sheet.Cell(2 + index, 1).Value(months[index]);
            sheet.Cell(2 + index, 2).Value(10 * (index + 1));
            sheet.Cell(7 + index, 4).Value(100 * (index + 1));
        }
        sheet.RowHidden(3, true);
        ExcelChart chart = sheet.AddChart(OfficeChartType.ColumnClustered, ExcelChartDataRange.From(new[] {
            new ExcelChartSeriesRange("S1", "A2:A5", "B2:B5"), new ExcelChartSeriesRange("S2", "A2:A5", "D7:D10") }),
            new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 6 });

        Assert.True(chart.TryGetSnapshot(out ExcelChartInfo snapshot));

        Assert.Equal(new[] { "Jan", "Mar", "Apr", "" }, snapshot.Data.Categories);
        Assert.Equal(new[] { 10D, 30D, 40D, double.NaN }, snapshot.Data.Series[0].Values);
        Assert.Equal(new[] { 100D, 200D, 300D, 400D }, snapshot.Data.Series[1].Values);
    }

    [Fact]
    public void ShorterSeriesWithoutCategoriesLosesItsHiddenCells() {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Data");
        for (int row = 2; row <= 5; row++) {
            sheet.Cell(row, 2).Value(10 * row);
            sheet.Cell(row, 3).Value(100 * row);
        }
        sheet.RowHidden(3, true);
        sheet.AddChart(OfficeChartType.ColumnClustered, ExcelChartDataRange.From(new[] {
            new ExcelChartSeriesRange("S1", "A2:A5", "B2:B5"), new ExcelChartSeriesRange("S2", "A2:A5", "C2:C5") }),
            new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 6 });
        using ExcelDocument edited = EditChart(document, chartSpace => {
            foreach (var categories in chartSpace.Descendants<C.CategoryAxisData>().ToArray()) categories.Remove();
            C.Values values = chartSpace.Descendants<C.Values>().First();
            values.Descendants<C.Formula>().Single().Text = "Data!$B$2:$B$4";
            values.Descendants<C.NumberingCache>().SingleOrDefault()?.Remove();
        });

        Assert.True(edited.Sheets[0].Charts.Single().TryGetSnapshot(out ExcelChartInfo snapshot));

        Assert.Equal(new[] { "1", "2", "3" }, snapshot.Data.Categories);
        Assert.Equal(new[] { 20D, 40D, double.NaN }, snapshot.Data.Series[0].Values);
        Assert.Equal(new[] { 200D, 400D, 500D }, snapshot.Data.Series[1].Values);
    }

    [Fact]
    public void SnapshotLeavesOutASeriesWhoseColumnIsHiddenAndKeepsTheOthersFormatting() {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = Sheet(document);
        sheet.Cell(1, 3).Value("Plan");
        sheet.Cell(2, 3).Value(100);
        sheet.Cell(3, 3).Value(110);
        sheet.Cell(4, 3).Value(130);
        ExcelChart chart = sheet.AddChart(OfficeChartType.ColumnClustered, "A1:C4", new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 5 });
        using ExcelDocument edited = EditChart(document, chartSpace => {
            C.BarChartSeries plan = chartSpace.Descendants<C.BarChartSeries>().ElementAt(1);
            plan.RemoveAllChildren<C.ChartShapeProperties>();
            plan.InsertAfter(new C.ChartShapeProperties(new A.SolidFill(new A.RgbColorModelHex { Val = "FF0000" })), plan.GetFirstChild<C.SeriesText>());
        });
        sheet = edited.Sheets[0];
        chart = Assert.Single(sheet.Charts);
        sheet.ColumnHidden(2, true);

        Assert.True(chart.TryGetSnapshot(out ExcelChartInfo snapshot));

        OfficeSeries series = Assert.Single(snapshot.Data.Series);
        Assert.Equal("Plan", series.Name);
        Assert.Equal(new[] { 100D, 110D, 130D }, series.Values);
        Assert.Equal("FF0000", series.Color?.ToRgbHex());
    }

    [Fact]
    public void SnapshotLeavesCategoryLabelsEmptyWhenOnlyTheirColumnIsHidden() {
        // Excel 16 draws the three visible values with empty category labels.
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Data");
        for (int index = 0; index < 3; index++) {
            sheet.Cell(2 + index, 1).Value("Cat" + (index + 2));
            sheet.Cell(7 + index, 4).Value(10 * (index + 7));
        }
        sheet.ColumnHidden(1, true);
        ExcelChart chart = sheet.AddChart(OfficeChartType.ColumnClustered, ExcelChartDataRange.From(new[] {
            new ExcelChartSeriesRange("S1", "A2:A4", "D7:D9") }), new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 6 });

        Assert.True(chart.TryGetSnapshot(out ExcelChartInfo snapshot));

        Assert.Equal(new[] { "", "", "" }, snapshot.Data.Categories);
        Assert.Equal(new[] { 70D, 80D, 90D }, snapshot.Data.Series.Single().Values);
    }

    [Fact]
    public void SnapshotTakesCategoryLabelsFromTheFirstSeriesStillPlotted() {
        // With the first series hidden, Excel 16 labels the axis from the next series' own category cells.
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Data");
        string[] months = { "Jan", "Feb", "Mar" }, letters = { "X", "Y", "Z" };
        for (int index = 0; index < 3; index++) {
            sheet.Cell(2 + index, 1).Value(months[index]);
            sheet.Cell(2 + index, 2).Value(10 * (index + 1));
            sheet.Cell(6 + index, 1).Value(letters[index]);
            sheet.Cell(6 + index, 3).Value(100 * (index + 1));
        }
        sheet.ColumnHidden(2, true);
        ExcelChart chart = sheet.AddChart(OfficeChartType.ColumnClustered, ExcelChartDataRange.From(new[] {
            new ExcelChartSeriesRange("S1", "A2:A4", "B2:B4"), new ExcelChartSeriesRange("S2", "A2:A4", "C6:C8") }),
            new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 6 });
        // Office files can give each series its own category cells; point the second series at X, Y and Z.
        using ExcelDocument edited = EditChart(document, chartSpace => {
            C.CategoryAxisData second = chartSpace.Descendants<C.BarChartSeries>().ElementAt(1).GetFirstChild<C.CategoryAxisData>()!;
            second.Descendants<C.Formula>().Single().Text = "Data!$A$6:$A$8";
            C.StringPoint[] points = second.Descendants<C.StringPoint>().OrderBy(point => point.Index!.Value).ToArray();
            for (int index = 0; index < points.Length; index++) points[index].NumericValue!.Text = letters[index];
        });
        chart = Assert.Single(edited.Sheets[0].Charts);

        Assert.True(chart.TryGetSnapshot(out ExcelChartInfo snapshot));

        Assert.Equal(letters, snapshot.Data.Categories);
        Assert.Equal(new[] { 100D, 200D, 300D }, Assert.Single(snapshot.Data.Series).Values);
    }

    [Fact]
    public void ChartWhoseEverySeriesIsHiddenHasNoSnapshot() {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = Sheet(document);
        ExcelChart chart = sheet.AddChart(OfficeChartType.ColumnClustered, "A1:B4", new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 4 });
        sheet.ColumnHidden(2, true);

        // Excel plots nothing, so the hidden values must not come back as a chart.
        Assert.False(chart.TryGetSnapshot(out _));
    }

    [Fact]
    public void SnapshotLeavesOutRowsWithoutRecordsWhenTheSheetHidesRowsByDefault() {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = Sheet(document);
        sheet.Cell(5, 1).Value("Apr");
        sheet.Cell(5, 2).Value(170);
        ExcelChart chart = sheet.AddChart(OfficeChartType.Line, "A1:B5", new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 4 });
        using ExcelDocument edited = SdkPackageSnapshot.EditAndLoad(document, package => {
            S.Worksheet worksheet = package.WorkbookPart!.WorksheetParts.Single().Worksheet!;
            // Under a zero-height default a row without a record is hidden; rows with records stay visible.
            worksheet.GetFirstChild<S.SheetData>()!.Elements<S.Row>().Single(row => row.RowIndex?.Value == 4U).Remove();
            S.SheetFormatProperties format = worksheet.GetFirstChild<S.SheetFormatProperties>() ??
                worksheet.InsertBefore(new S.SheetFormatProperties { DefaultRowHeight = 15D },
                    (DocumentFormat.OpenXml.OpenXmlElement?)worksheet.GetFirstChild<S.Columns>() ?? worksheet.GetFirstChild<S.SheetData>());
            format.ZeroHeight = true;
            worksheet.Save();
        });
        chart = Assert.Single(edited.Sheets[0].Charts);

        Assert.True(chart.TryGetSnapshot(out ExcelChartInfo snapshot));

        Assert.Equal(new[] { "Jan", "Feb", "Apr" }, snapshot.Data.Categories);
        Assert.Equal(new[] { 120D, double.NaN, 170D }, snapshot.Data.Series.Single().Values);
    }

    [Fact]
    public void SnapshotDrawsLogarithmicAndReversedValueAxes() {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = Sheet(document);
        ExcelChart chart = sheet.AddChart(OfficeChartType.ColumnClustered, "A1:B4", new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 4 });
        using ExcelDocument edited = EditChart(document, chartSpace => {
            C.Scaling scaling = chartSpace.Descendants<C.ValueAxis>().Single().Scaling!;
            scaling.PrependChild(new C.LogBase { Val = 10 });
            scaling.GetFirstChild<C.Orientation>()!.Val = C.OrientationValues.MaxMin;
        });
        chart = Assert.Single(edited.Sheets[0].Charts);

        Assert.True(chart.TryGetSnapshot(out ExcelChartInfo snapshot));

        Assert.Equal(10D, snapshot.Layout!.VerticalAxisLogBase);
        Assert.True(snapshot.Layout.ReverseVerticalValueAxis);
    }

    [Fact]
    public void CustomErrorAmountsFollowTheVisiblePointsTheyBelongTo() {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = Sheet(document);
        sheet.Cell(3, 2).Value(140);
        sheet.Cell(2, 3).Value(10);
        sheet.Cell(3, 3).Value(20);
        sheet.Cell(4, 3).Value(90);
        sheet.RowHidden(3, true);
        ExcelChart chart = sheet.AddChart(OfficeChartType.Line, "A1:B4", new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 5 });
        using ExcelDocument edited = EditChart(document, chartSpace => {
            C.LineChartSeries series = chartSpace.Descendants<C.LineChartSeries>().Single();
            series.InsertBefore(new C.ErrorBars(new C.ErrorDirection { Val = C.ErrorBarDirectionValues.Y },
                    new C.ErrorBarType { Val = C.ErrorBarValues.Plus }, new C.ErrorBarValueType { Val = C.ErrorValues.Custom },
                    new C.NoEndCap { Val = false },
                    new C.Plus(new C.NumberReference(new C.Formula("Data!$C$2:$C$4"), new C.NumberingCache(new C.FormatCode("General"),
                        new C.PointCount { Val = 3U },
                        new C.NumericPoint(new C.NumericValue("10")) { Index = 0U },
                        new C.NumericPoint(new C.NumericValue("20")) { Index = 1U },
                        new C.NumericPoint(new C.NumericValue("90")) { Index = 2U })))),
                series.GetFirstChild<C.CategoryAxisData>());
        });
        chart = Assert.Single(edited.Sheets[0].Charts);

        string svg = System.Text.Encoding.UTF8.GetString(chart.ToImage(new OfficeIMO.OfficeChartImageExportOptions { Format = OfficeImageExportFormat.Svg }).Bytes);

        // March (160) keeps its own +90 once February's row is hidden, so the value axis reaches 250.
        double largest = System.Text.RegularExpressions.Regex.Matches(svg, ">([0-9]+)<").Cast<System.Text.RegularExpressions.Match>()
            .Select(match => double.Parse(match.Groups[1].Value, System.Globalization.CultureInfo.InvariantCulture)).Max();
        Assert.True(largest >= 250D, $"The value axis reaches {largest}.");
    }

    [Theory]
    [InlineData("<a:effectLst><a:outerShdw blurRad=\"0\" dist=\"63500\" dir=\"0\"><a:srgbClr val=\"00B050\"/></a:outerShdw></a:effectLst>", true)]
    [InlineData("<a:effectLst><a:glow rad=\"63500\"><a:srgbClr val=\"00B050\"/></a:glow></a:effectLst>", false)]
    public void ShadowsOfASeriesAreDrawnAndOtherEffectsReported(string effects, bool drawn) {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = Sheet(document);
        sheet.AddChart(OfficeChartType.ColumnClustered, "A1:B4", new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 4 });
        using ExcelDocument edited = EditChart(document, chartSpace => {
            C.BarChartSeries series = chartSpace.Descendants<C.BarChartSeries>().Single();
            series.RemoveAllChildren<C.ChartShapeProperties>();
            series.InsertAfter(new C.ChartShapeProperties("<c:spPr xmlns:c=\"http://schemas.openxmlformats.org/drawingml/2006/chart\" " +
                "xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\"><a:solidFill><a:srgbClr val=\"4472C4\"/></a:solidFill>" + effects + "</c:spPr>"),
                series.GetFirstChild<C.SeriesText>());
        });

        OfficeImageExportResult image = Assert.Single(edited.Sheets[0].Charts).ToImage(
            new OfficeIMO.OfficeChartImageExportOptions { Format = OfficeImageExportFormat.Svg });

        Assert.Equal(drawn, System.Text.Encoding.UTF8.GetString(image.Bytes).IndexOf("#00B050", StringComparison.OrdinalIgnoreCase) >= 0);
        Assert.Equal(!drawn, image.Diagnostics.Any(diagnostic => diagnostic.Code == ExcelImageExportDiagnosticCodes.ChartSeriesStyleApproximation));
    }

    [Fact]
    public void HiddenPointsKeepTheirInversionToThemselves() {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Data");
        sheet.Cell(2, 2).Value(-10);
        sheet.Cell(3, 2).Value(-20);
        sheet.RowHidden(2, true);
        sheet.AddChart(OfficeChartType.ColumnClustered, ExcelChartDataRange.From(new[] { new ExcelChartSeriesRange("S", "A2:A3", "B2:B3") }), new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 6 });
        using ExcelDocument edited = EditChart(document, chartSpace => {
            chartSpace.Descendants<C.Legend>().SingleOrDefault()?.Remove();
            C.BarChartSeries series = chartSpace.Descendants<C.BarChartSeries>().Single();
            series.RemoveAllChildren<C.InvertIfNegative>();
            series.RemoveAllChildren<C.ChartShapeProperties>();
            var paint = new C.ChartShapeProperties(new A.SolidFill(new A.RgbColorModelHex { Val = "7300A3" }));
            series.InsertAfter(paint, series.GetFirstChild<C.SeriesText>());
            var invert = series.InsertAfter(new C.InvertIfNegative { Val = true }, paint);
            series.InsertAfter(new C.DataPoint(new C.Index { Val = 0U }, new C.InvertIfNegative { Val = false }), invert);
        });

        string svg = System.Text.Encoding.UTF8.GetString(Assert.Single(edited.Sheets[0].Charts).ToImage(new OfficeIMO.OfficeChartImageExportOptions { Format = OfficeImageExportFormat.Svg }).Bytes);

        Assert.DoesNotContain("#7300A3", svg, StringComparison.OrdinalIgnoreCase);
    }

    private static ExcelDocument EditChart(ExcelDocument document, Action<C.ChartSpace> edit) =>
        SdkPackageSnapshot.EditAndLoad(document, package => {
            ChartPart part = Assert.Single(package.WorkbookPart!.WorksheetParts.Single().DrawingsPart!.ChartParts);
            edit(part.ChartSpace!);
            part.ChartSpace!.Save();
        });

    private static ExcelSheet Sheet(ExcelDocument document) {
        ExcelSheet sheet = document.AddSheet("Data");
        sheet.Cell(1, 1).Value("Month");
        sheet.Cell(1, 2).Value("Actual");
        sheet.Cell(2, 1).Value("Jan");
        sheet.Cell(2, 2).Value(120);
        sheet.Cell(3, 1).Value("Feb");
        sheet.Cell(4, 1).Value("Mar");
        sheet.Cell(4, 2).Value(160);
        return sheet;
    }
}
