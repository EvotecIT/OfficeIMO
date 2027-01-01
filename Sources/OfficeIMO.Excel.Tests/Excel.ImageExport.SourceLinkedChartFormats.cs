using OfficeIMO.Excel;
using OfficeIMO.Drawing;
using Xunit;

namespace OfficeIMO.Tests;

public class ExcelSourceLinkedChartFormatTests {
    [Fact]
    public void ChartAxis_InheritsNamedStyleNumberFormat() {
        using var document = ExcelDocument.Create(new MemoryStream());
        var sheet = document.AddSheet("Named");
        sheet.Cell(1, 1).Value("Region"); sheet.Cell(1, 2).Value("Score");
        sheet.Cell(2, 1).Value("North"); sheet.Cell(2, 2).Value(.94); sheet.Cell(2, 2).NumberFormat("0%");
        sheet.AddChart(OfficeIMO.OfficeChartType.ColumnClustered, "A1:B2", new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 4 });

        uint styleIndex = sheet.TryGetExistingCell(2, 2)!.StyleIndex!.Value;
        using var edited = EditStylesheet(document, stylesheet => {
            stylesheet.CellStyleFormats!.Append(new DocumentFormat.OpenXml.Spreadsheet.CellFormat { NumberFormatId = 9U });
            var format = stylesheet.CellFormats!.Elements<DocumentFormat.OpenXml.Spreadsheet.CellFormat>()
                .ElementAt((int)styleIndex);
            format.NumberFormatId = null;
            format.ApplyNumberFormat = null;
            format.FormatId = 1U;
        });

        var snapshot = Assert.Single(edited["Named"].Range("A1:J12").CreateVisualSnapshot().Charts).Snapshot;
        Assert.Equal("0%", snapshot.Layout!.VerticalAxisNumberFormat);
    }

    [Theory]
    [InlineData(23U)]
    [InlineData(165U)]
    public void ChartAxis_PreservesDeclaredFallbackForUnknownSourceFormats(uint id) {
        using var document = ExcelDocument.Create(new MemoryStream());
        var sheet = document.AddSheet("Unknown");
        sheet.Cell(1, 1).Value("Region"); sheet.Cell(1, 2).Value("Score");
        sheet.Cell(2, 1).Value("North"); sheet.Cell(2, 2).Value(.94); sheet.Cell(2, 2).NumberFormat("0%");
        var chart = sheet.AddChart(OfficeIMO.OfficeChartType.ColumnClustered, "A1:B2", new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 4 });
        chart.ValueAxisNumberFormat("0%", sourceLinked: true);
        using var edited = EditStylesheet(document, stylesheet =>
            stylesheet.CellFormats!.Elements<DocumentFormat.OpenXml.Spreadsheet.CellFormat>().Last().NumberFormatId = id);
        var snapshot = edited["Unknown"].Range("A1:J12").CreateVisualSnapshot();
        Assert.Equal("0%", Assert.Single(snapshot.Charts).Snapshot.Layout!.VerticalAxisNumberFormat);
        var result = edited["Unknown"].Range("A1:J12").ToImage(new ExcelImageExportOptions { Format = OfficeImageExportFormat.Svg });
        Assert.Contains(result.Diagnostics, item => item.Code == ExcelImageExportDiagnosticCodes.ChartAxisNumberFormatApproximation);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ChartAxis_ReportsOverflowingSourceNumberFormatIds(bool custom) {
        using var document = ExcelDocument.Create(new MemoryStream());
        var sheet = document.AddSheet("Overflow");
        sheet.Cell(1, 1).Value("Region"); sheet.Cell(1, 2).Value("Score");
        sheet.Cell(2, 1).Value("North"); sheet.Cell(2, 2).Value(.94); sheet.Cell(2, 2).NumberFormat("0%");
        sheet.AddChart(OfficeIMO.OfficeChartType.ColumnClustered, "A1:B2", new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 4 });
        using var edited = EditStylesheet(document, stylesheet => {
            var id = new DocumentFormat.OpenXml.UInt32Value { InnerText = "4294967296" };
            if (custom) {
                var formats = stylesheet.NumberingFormats ?? new DocumentFormat.OpenXml.Spreadsheet.NumberingFormats();
                if (formats.Parent == null) stylesheet.AddChild(formats, true);
                formats.Append(new DocumentFormat.OpenXml.Spreadsheet.NumberingFormat { NumberFormatId = id, FormatCode = "0%" });
            } else stylesheet.CellFormats!.Elements<DocumentFormat.OpenXml.Spreadsheet.CellFormat>().Last().NumberFormatId = id;
        });
        var result = edited["Overflow"].Range("A1:J12").ToImage(new ExcelImageExportOptions { Format = OfficeImageExportFormat.Svg });
        Assert.Contains(result.Diagnostics, item => item.Code == ExcelImageExportDiagnosticCodes.ChartAxisNumberFormatApproximation);
    }
    [Theory]
    [InlineData(0)]
    [InlineData(1)]
    [InlineData(2)]
    [InlineData(3)]
    public void ChartAxis_UsesCellThenRowThenColumnNumberFormats(int precedence) {
        using var document = ExcelDocument.Create(new MemoryStream());
        var sheet = document.AddSheet("Inherited");
        sheet.Cell(1, 1).Value("Region"); sheet.Cell(1, 2).Value("Score");
        sheet.Cell(2, 1).Value("North"); sheet.Cell(2, 2).Value(.94); sheet.Cell(2, 2).NumberFormat("0%");
        uint percentage = sheet.TryGetExistingCell(2, 2)!.StyleIndex!.Value;
        using var edited = SdkPackageSnapshot.EditAndLoad(document, package => {
            var worksheet = package.WorkbookPart!.WorksheetParts.Single().Worksheet!;
            var row = worksheet.Descendants<DocumentFormat.OpenXml.Spreadsheet.Row>().Single(item => item.RowIndex?.Value == 2U);
            var cell = row.Elements<DocumentFormat.OpenXml.Spreadsheet.Cell>().Single(item => item.CellReference?.Value == "B2");
            cell.StyleIndex = precedence == 2 ? 0U : null;
            worksheet.AddChild(new DocumentFormat.OpenXml.Spreadsheet.Columns(new DocumentFormat.OpenXml.Spreadsheet.Column { Min = 2, Max = 2, Style = precedence is 0 or 3 ? percentage : 0U }), true);
            if (precedence > 0) { row.StyleIndex = precedence == 3 ? 0U : percentage; row.CustomFormat = precedence != 3; }
        });
        sheet = edited["Inherited"];
        sheet.AddChart(OfficeIMO.OfficeChartType.ColumnClustered, "A1:B2", new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 4 });
        var visual = Assert.Single(sheet.Range("A1:J12").CreateVisualSnapshot().Charts).Snapshot;
        Assert.Equal(precedence == 2 ? "General" : "0%", visual.Layout!.VerticalAxisNumberFormat);
    }

    [Fact]
    public void ChartAxis_UsesExplicitStyleOnCellWithImplicitReference() {
        using var document = ExcelDocument.Create(new MemoryStream());
        var sheet = document.AddSheet("Implicit");
        sheet.Cell(1, 1).Value("Region"); sheet.Cell(1, 2).Value("Score");
        sheet.Cell(2, 1).Value("North"); sheet.Cell(2, 2).Value(.94); sheet.Cell(2, 2).NumberFormat("0%");
        sheet.AddChart(OfficeIMO.OfficeChartType.ColumnClustered, "A1:B2", new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 4 });
        var cell = sheet.TryGetExistingCell(2, 2)!;
        Assert.NotNull(cell.StyleIndex);
        // A row read with a cell that has no reference holds its cells as markup.
        cell.Row!.Cells();
        cell.Reference = null;

        var visual = Assert.Single(sheet.Range("A1:J12").CreateVisualSnapshot().Charts).Snapshot;
        Assert.Equal("0%", visual.Layout!.VerticalAxisNumberFormat);
    }

    [Fact]
    public void ChartAxis_ShowsEachNumericCategoryInTheFormatOfItsCell() {
        using var document = ExcelDocument.Create(new MemoryStream());
        var sheet = document.AddSheet("Categories");
        sheet.Cell(1, 1).Value("Fraction"); sheet.Cell(1, 2).Value("Count");
        sheet.Cell(2, 1).Value(.94); sheet.Cell(2, 1).NumberFormat("0%"); sheet.Cell(2, 2).Value(2);
        sheet.Cell(3, 1).Value(.82); sheet.Cell(3, 2).Value(3);
        sheet.AddChart(OfficeIMO.OfficeChartType.ColumnClustered, "A1:B3", new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 4 });
        using var edited = SdkPackageSnapshot.EditAndLoad(document, package => {
            var category = package.WorkbookPart!.WorksheetParts.Single().DrawingsPart!.ChartParts.Single().ChartSpace!
                .Descendants<DocumentFormat.OpenXml.Drawing.Charts.CategoryAxisData>().Single();
            category.RemoveAllChildren();
            category.Append(new DocumentFormat.OpenXml.Drawing.Charts.NumberReference(new DocumentFormat.OpenXml.Drawing.Charts.Formula("Categories!$A$2:$A$3"),
                new DocumentFormat.OpenXml.Drawing.Charts.NumberingCache(new DocumentFormat.OpenXml.Drawing.Charts.FormatCode("General"),
                    new DocumentFormat.OpenXml.Drawing.Charts.PointCount { Val = 2 },
                    new DocumentFormat.OpenXml.Drawing.Charts.NumericPoint(new DocumentFormat.OpenXml.Drawing.Charts.NumericValue("0.94")) { Index = 0 },
                    new DocumentFormat.OpenXml.Drawing.Charts.NumericPoint(new DocumentFormat.OpenXml.Drawing.Charts.NumericValue("0.82")) { Index = 1 })));
        });
        var result = edited["Categories"].Range("A1:J12").ToImage(new ExcelImageExportOptions { Format = OfficeImageExportFormat.Svg });
        Assert.DoesNotContain(result.Diagnostics, item => item.Code == ExcelImageExportDiagnosticCodes.ChartAxisNumberFormatApproximation);
        string svg = System.Text.Encoding.UTF8.GetString(result.Bytes);
        Assert.Contains(">94%<", svg);
        Assert.Contains(">0.82<", svg);
    }
    [Fact]
    public void ChartAxis_ReportsStylesheetsBeyondTheResolutionWorkBound() {
        using var document = ExcelDocument.Create(new MemoryStream());
        var sheet = document.AddSheet("Styles");
        sheet.Cell(1, 1).Value("Region"); sheet.Cell(1, 2).Value("Score");
        sheet.Cell(2, 1).Value("North"); sheet.Cell(2, 2).Value(.94); sheet.Cell(2, 2).NumberFormat("0%");
        sheet.AddChart(OfficeIMO.OfficeChartType.ColumnClustered, "A1:B2", new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 4 });
        using var edited = EditStylesheet(document, stylesheet => {
            var formats = stylesheet.CellFormats!;
            for (int index = formats.ChildElements.Count; index <= 100_000; index++)
                formats.Append(new DocumentFormat.OpenXml.Spreadsheet.CellFormat { NumberFormatId = 9 });
        });
        var result = edited["Styles"].Range("A1:J12").ToImage(new ExcelImageExportOptions { Format = OfficeImageExportFormat.Svg });
        Assert.Contains(result.Diagnostics, item => item.Code == ExcelImageExportDiagnosticCodes.ChartAxisNumberFormatApproximation);
    }
    [Fact]
    public void ChartAxis_UsesTheFormatOfTheFirstCell() {
        using var document = ExcelDocument.Create(Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx"));
        var sheet = document.AddSheet("Mixed");
        sheet.Cell(1, 1).Value("Region"); sheet.Cell(1, 2).Value("Score");
        sheet.Cell(2, 1).Value("North"); sheet.Cell(2, 2).Value(.94); sheet.Cell(2, 2).NumberFormat("0%");
        sheet.Cell(3, 1).Value("South"); sheet.Cell(3, 2).Value(.82);
        sheet.AddChart(OfficeIMO.OfficeChartType.ColumnClustered, "A1:B3", new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 4 });
        var result = sheet.Range("A1:J12").ToImage(new ExcelImageExportOptions { Format = OfficeImageExportFormat.Svg });
        Assert.DoesNotContain(result.Diagnostics, item => item.Code == ExcelImageExportDiagnosticCodes.ChartAxisNumberFormatApproximation);
        Assert.Contains("80%", System.Text.Encoding.UTF8.GetString(result.Bytes));
    }
    [Theory]
    [InlineData(OfficeChartType.ColumnClustered, true)]
    [InlineData(OfficeChartType.BarClustered, true)]
    [InlineData(OfficeChartType.ColumnClustered, false)]
    public void ChartAxis_UsesSourcePercentageOnlyWhenLinked(OfficeChartType kind, bool sourceLinked) {
        using var document = ExcelDocument.Create(Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx"));
        var sheet = document.AddSheet("Source");
        sheet.Cell(1, 1).Value("Region"); sheet.Cell(1, 2).Value("Score");
        sheet.Cell(2, 1).Value("North"); sheet.Cell(2, 2).Value(.94); sheet.Cell(2, 2).NumberFormat("0%");
        sheet.Cell(3, 1).Value("South"); sheet.Cell(3, 2).Value(.82); sheet.Cell(3, 2).NumberFormat("0%");
        var chart = sheet.AddChart(kind, "A1:B3", new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 4 });
        chart.ValueAxisNumberFormat("General", sourceLinked);
        var visual = Assert.Single(sheet.Range("A1:J12").CreateVisualSnapshot().Charts).Snapshot;
        string? format = kind == OfficeChartType.BarClustered ? visual.Layout!.HorizontalAxisNumberFormat : visual.Layout!.VerticalAxisNumberFormat;
        Assert.Equal(sourceLinked ? "0%" : "General", format);
    }

    [Fact]
    public void ChartLabels_ReportCellsThatCannotBeReadAndFollowTheOthers() {
        using var document = ExcelDocument.Create(new MemoryStream());
        var sheet = document.AddSheet("Labels");
        sheet.Cell(1, 1).Value("Region"); sheet.Cell(1, 2).Value("Score");
        sheet.Cell(2, 1).Value("North"); sheet.Cell(2, 2).Value(.94); sheet.Cell(2, 2).NumberFormat("0%");
        sheet.Cell(3, 1).Value("South"); sheet.Cell(3, 2).Value(.5); sheet.Cell(3, 2).NumberFormat("0.000");
        var chart = sheet.AddChart(OfficeChartType.Pie, "A1:B3", new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 4 });
        chart.DataLabels(new OfficeChartDataLabelTemplate { ShowValue = true });

        ExcelDocument Edit(Action<DocumentFormat.OpenXml.Drawing.Charts.NumberReference> edit) => SdkPackageSnapshot.EditAndLoad(document, package =>
            edit(package.WorkbookPart!.WorksheetParts.Single().DrawingsPart!.ChartParts.Single().ChartSpace!
                .Descendants<DocumentFormat.OpenXml.Drawing.Charts.Values>().Single().NumberReference!));
        OfficeImageExportResult Draw(ExcelDocument workbook) => workbook["Labels"].Range("A1:J20").ToImage(new ExcelImageExportOptions { Format = OfficeImageExportFormat.Svg });

        // The cell was filled after the chart last stored its points.
        using ExcelDocument filled = Edit(values => values.NumberingCache!.Elements<DocumentFormat.OpenXml.Drawing.Charts.NumericPoint>().Last().Remove());
        var result = Draw(filled);
        Assert.Contains(">0.500<", System.Text.Encoding.UTF8.GetString(result.Bytes));
        Assert.DoesNotContain(result.Diagnostics, item => item.Code == ExcelImageExportDiagnosticCodes.ChartAxisNumberFormatApproximation);

        using ExcelDocument missing = Edit(values => values.Formula!.Text = "Missing!$B$2:$B$3");
        Assert.Contains(Draw(missing).Diagnostics, item => item.Code == ExcelImageExportDiagnosticCodes.ChartAxisNumberFormatApproximation);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)] // A hidden series before the labelled one moves it to the front of the drawn data.
    public void BubbleLabels_ShowEachPartInTheFormatOfItsCellOnLabelledSeriesOnly(bool hiddenFirst) {
        using var document = ExcelDocument.Create(new MemoryStream());
        var sheet = document.AddSheet("Bubbles");
        double[,] rows = { { 2, .3, 4 }, { 6, .6, 9 }, { 3, .8, 5 }, { 7, .2, 8 } };
        for (int row = 0; row < 4; row++)
            for (int column = 0; column < 3; column++) {
                sheet.Cell(row + 1, column + 1).Value(rows[row, column]);
                sheet.Cell(row + 1, column + 1).NumberFormat(new[] { "0.0", "0%", "0.000" }[column]);
            }
        var ranges = new List<ExcelChartSeriesRange> {
            new("First", "A1:A2", "B1:B2", "C1:C2"),
            new("Second", "A3:A4", "B3:B4", "C3:C4")
        };
        if (hiddenFirst) {
            for (int column = 0; column < 3; column++) sheet.Cell(5, column + 1).Value(rows[0, column]);
            ranges.Insert(0, new ExcelChartSeriesRange("Hidden", "A5:A5", "B5:B5", "C5:C5"));
        }
        sheet.AddChart(OfficeChartType.Bubble, ExcelChartDataRange.From(ranges), new ExcelChartOptions { Row = 6, Column = 1 });
        if (hiddenFirst) sheet.RowHidden(5, true);
        using ExcelDocument labelled = SdkPackageSnapshot.EditAndLoad(document, package => {
            var series = package.WorkbookPart!.WorksheetParts.Single().DrawingsPart!.ChartParts.Single().ChartSpace!
                .Descendants<DocumentFormat.OpenXml.Drawing.Charts.BubbleChartSeries>().ElementAt(hiddenFirst ? 1 : 0);
            series.RemoveAllChildren<DocumentFormat.OpenXml.Drawing.Charts.DataLabels>();
            series.AddChild(new DocumentFormat.OpenXml.Drawing.Charts.DataLabels(
                new DocumentFormat.OpenXml.Drawing.Charts.ShowValue { Val = true },
                new DocumentFormat.OpenXml.Drawing.Charts.ShowCategoryName { Val = true },
                new DocumentFormat.OpenXml.Drawing.Charts.ShowBubbleSize { Val = true }), true);
            if (hiddenFirst) {
                var hidden = series.Parent!.Elements<DocumentFormat.OpenXml.Drawing.Charts.BubbleChartSeries>().First();
                hidden.RemoveAllChildren<DocumentFormat.OpenXml.Drawing.Charts.DataLabels>();
                hidden.AddChild(new DocumentFormat.OpenXml.Drawing.Charts.DataLabels(
                    new DocumentFormat.OpenXml.Drawing.Charts.TextProperties(new DocumentFormat.OpenXml.Drawing.BodyProperties(),
                        new DocumentFormat.OpenXml.Drawing.Paragraph(new DocumentFormat.OpenXml.Drawing.ParagraphProperties(
                            new DocumentFormat.OpenXml.Drawing.DefaultRunProperties(new DocumentFormat.OpenXml.Drawing.SolidFill(
                                new DocumentFormat.OpenXml.Drawing.RgbColorModelHex { Val = "FF00FF" })) { FontSize = 2300 }))),
                    new DocumentFormat.OpenXml.Drawing.Charts.ShowSeriesName { Val = true }), true);
            }
            // Excel stores the plotted numbers, which stand in for those of the hidden series.
            var numbers = series.GetFirstChild<DocumentFormat.OpenXml.Drawing.Charts.XValues>()!.NumberReference!;
            numbers.NumberingCache = new DocumentFormat.OpenXml.Drawing.Charts.NumberingCache(
                new DocumentFormat.OpenXml.Drawing.Charts.FormatCode("0.0"), new DocumentFormat.OpenXml.Drawing.Charts.PointCount { Val = 2 },
                new DocumentFormat.OpenXml.Drawing.Charts.NumericPoint(new DocumentFormat.OpenXml.Drawing.Charts.NumericValue("2")) { Index = 0 },
                new DocumentFormat.OpenXml.Drawing.Charts.NumericPoint(new DocumentFormat.OpenXml.Drawing.Charts.NumericValue("6")) { Index = 1 });
        });

        string svg = System.Text.Encoding.UTF8.GetString(labelled["Bubbles"].Range("A1:J24").ToImage(new ExcelImageExportOptions { Format = OfficeImageExportFormat.Svg }).Bytes);
        Assert.Contains(">2.0; 30%; 4.000<", svg);
        Assert.Contains(">6.0; 60%; 9.000<", svg);
        Assert.DoesNotContain("3.0; 80%", svg);
        Assert.DoesNotContain("FF00FF", svg, StringComparison.OrdinalIgnoreCase);
        Assert.DoesNotContain("font-size=\"23", svg, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("deleted", false, false)]
    [InlineData("inherited", true, true)]
    [InlineData("different", true, false)]
    public void BubbleLabels_OfTheChartFollowTheSettingsOfEachSeries(string kind, bool first, bool second) {
        using var document = ExcelDocument.Create(new MemoryStream());
        var sheet = document.AddSheet("Bubbles");
        double[,] rows = { { 2, 31.5, 4 }, { 6, 62.5, 9 }, { 3, 83.5, 5 }, { 7, 24.5, 8 } };
        for (int row = 0; row < 4; row++)
            for (int column = 0; column < 3; column++) sheet.Cell(row + 1, column + 1).Value(rows[row, column]);
        sheet.AddChart(OfficeChartType.Bubble, ExcelChartDataRange.From(new[] {
            new ExcelChartSeriesRange("First", "A1:A2", "B1:B2", "C1:C2"),
            new ExcelChartSeriesRange("Second", "A3:A4", "B3:B4", "C3:C4") }), new ExcelChartOptions { Row = 6, Column = 1 });
        using ExcelDocument labelled = SdkPackageSnapshot.EditAndLoad(document, package => {
            var chart = package.WorkbookPart!.WorksheetParts.Single().DrawingsPart!.ChartParts.Single().ChartSpace!
                .Descendants<DocumentFormat.OpenXml.Drawing.Charts.BubbleChart>().Single();
            chart.RemoveAllChildren<DocumentFormat.OpenXml.Drawing.Charts.DataLabels>();
            chart.AddChild(new DocumentFormat.OpenXml.Drawing.Charts.DataLabels(
                new DocumentFormat.OpenXml.Drawing.Charts.ShowValue { Val = true },
                new DocumentFormat.OpenXml.Drawing.Charts.ShowCategoryName { Val = true }), true);
            foreach (var series in chart.Elements<DocumentFormat.OpenXml.Drawing.Charts.BubbleChartSeries>()) {
                series.RemoveAllChildren<DocumentFormat.OpenXml.Drawing.Charts.DataLabels>();
                if (kind == "deleted") series.AddChild(new DocumentFormat.OpenXml.Drawing.Charts.DataLabels(new DocumentFormat.OpenXml.Drawing.Charts.Delete { Val = true }), true);
            }
            if (kind == "different") chart.Elements<DocumentFormat.OpenXml.Drawing.Charts.BubbleChartSeries>().Last().AddChild(
                new DocumentFormat.OpenXml.Drawing.Charts.DataLabels(new DocumentFormat.OpenXml.Drawing.Charts.ShowValue { Val = false }), true);
        });

        var image = labelled["Bubbles"].Range("A1:J24").ToImage(new ExcelImageExportOptions { Format = OfficeImageExportFormat.Svg, ChartRendering = { Fidelity = OfficeChartFidelity.BestEffort } });
        string svg = System.Text.Encoding.UTF8.GetString(image.Bytes);
        Assert.Equal(first, svg.Contains("; 31.5<", StringComparison.Ordinal));
        Assert.Equal(second, svg.Contains("; 83.5<", StringComparison.Ordinal));
        // The second series of the last case shows only the X values, one of which its cell and the axis show too.
        Assert.Equal(kind == "different" ? 3 : 2, System.Text.RegularExpressions.Regex.Matches(svg, ">7<").Count);
        Assert.DoesNotContain(image.Diagnostics, item => item.Code == OfficeDiagnosticCodes.ChartApproximation);
        Assert.True(labelled["Bubbles"].Charts.Single().TryGetSnapshot(out _));
    }

    [Fact]
    public void ChartAxis_TakesFormatsFromTheFirstSeriesThatIsNotHidden() {
        using var document = ExcelDocument.Create(new MemoryStream());
        var sheet = document.AddSheet("Hidden");
        for (int row = 1; row <= 2; row++)
            for (int column = 1; column <= 4; column++) {
                sheet.Cell(row, column).Value(row * .25);
                sheet.Cell(row, column).NumberFormat(column <= 2 ? "0%" : column == 3 ? "0.000" : "0.0000");
            }
        sheet.AddChart(OfficeChartType.ColumnClustered, ExcelChartDataRange.From(new[] {
            new ExcelChartSeriesRange("First", "A1:A2", "B1:B2"), new ExcelChartSeriesRange("Second", "A1:A2", "D1:D2") }),
            new ExcelChartOptions { Row = 6, Column = 6 });
        sheet.ColumnHidden(2, true);
        using ExcelDocument numeric = SdkPackageSnapshot.EditAndLoad(document, package => {
            foreach (var series in package.WorkbookPart!.WorksheetParts.Single().DrawingsPart!.ChartParts.Single().ChartSpace!.Descendants<DocumentFormat.OpenXml.Drawing.Charts.BarChartSeries>()) {
                var values = series.GetFirstChild<DocumentFormat.OpenXml.Drawing.Charts.Values>()!;
                var categories = series.GetFirstChild<DocumentFormat.OpenXml.Drawing.Charts.CategoryAxisData>()!;
                string column = values.NumberReference!.Formula!.Text.Contains("$B$") ? "A" : "C";
                var reference = (DocumentFormat.OpenXml.Drawing.Charts.NumberReference)values.NumberReference.CloneNode(true);
                reference.Formula!.Text = "Hidden!$" + column + "$1:$" + column + "$2";
                categories.RemoveAllChildren();
                categories.Append(reference);
            }
        });

        string svg = System.Text.Encoding.UTF8.GetString(numeric["Hidden"].Range("F1:P28").ToImage(new ExcelImageExportOptions { Format = OfficeImageExportFormat.Svg }).Bytes);
        Assert.Contains(">0.500<", svg);
        Assert.Contains(">0.5000<", svg);
        Assert.DoesNotContain("50%", svg);
    }

    [Fact]
    public void ChartPoints_KeepTheirColourAndLabelBesideHiddenRows() {
        using var document = ExcelDocument.Create(new MemoryStream());
        var sheet = document.AddSheet("Points");
        for (int row = 1; row <= 4; row++) {
            sheet.Cell(row, 1).Value("Name " + row);
            sheet.Cell(row, 2).Value(row * 10);
        }
        sheet.AddChart(OfficeChartType.ColumnClustered, ExcelChartDataRange.From(new[] { new ExcelChartSeriesRange("Values", "A1:A4", "B1:B4") }),
            new ExcelChartOptions { Row = 6, Column = 1 });
        sheet.RowHidden(2, true);
        using ExcelDocument edited = SdkPackageSnapshot.EditAndLoad(document, package => {
            var series = package.WorkbookPart!.WorksheetParts.Single().DrawingsPart!.ChartParts.Single().ChartSpace!
                .Descendants<DocumentFormat.OpenXml.Drawing.Charts.BarChartSeries>().Single();
            series.RemoveAllChildren<DocumentFormat.OpenXml.Drawing.Charts.DataLabels>();
            const string Names = "xmlns:c=\"http://schemas.openxmlformats.org/drawingml/2006/chart\" xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\"";
            string Shown(string value) => "<c:showLegendKey val=\"0\"/><c:showVal val=\"" + value + "\"/><c:showCatName val=\"0\"/><c:showSerName val=\"0\"/><c:showPercent val=\"0\"/><c:showBubbleSize val=\"0\"/>";
            series.AddChild(new DocumentFormat.OpenXml.Drawing.Charts.DataPoint("<c:dPt " + Names + "><c:idx val=\"2\"/><c:invertIfNegative val=\"0\"/><c:spPr><a:solidFill><a:srgbClr val=\"C00001\"/></a:solidFill></c:spPr></c:dPt>"), true);
            series.AddChild(new DocumentFormat.OpenXml.Drawing.Charts.DataLabels("<c:dLbls " + Names + "><c:dLbl><c:idx val=\"2\"/><c:tx><c:rich><a:bodyPr/><a:p><a:r><a:t>Third is </a:t></a:r>" +
                "<a:fld id=\"{11111111-1111-1111-1111-111111111111}\" type=\"VALUE\"><a:t>[VALUE]</a:t></a:fld></a:p></c:rich></c:tx>" + Shown("1") + "</c:dLbl>" + Shown("0") + "</c:dLbls>"), true);
        });

        Assert.True(edited["Points"].Charts.Single().TryGetSnapshot(out ExcelChartInfo snapshot));
        Assert.Equal(new double[] { 10, 30, 40 }, snapshot.Data.Series[0].Values);
        Assert.Equal(new OfficeColor?[] { null, OfficeColor.Parse("#C00001"), null }, snapshot.Data.Series[0].PointColors!);
        string svg = System.Text.Encoding.UTF8.GetString(edited["Points"].Range("A6:J24").ToImage(new ExcelImageExportOptions { Format = OfficeImageExportFormat.Svg }).Bytes);
        Assert.Contains(">Third is 30<", svg);
    }

    // Excel goes by the cells, also when the chart refers to them as text.
    [Fact]
    public void ChartAxis_ShowsDatesInTheFormatOfTheirCells() {
        using var document = ExcelDocument.Create(new MemoryStream());
        var sheet = document.AddSheet("Months");
        sheet.Cell(1, 1).Value("Month"); sheet.Cell(1, 2).Value("Sales");
        for (int month = 1; month <= 3; month++) {
            sheet.Cell(month + 1, 1).Value(new DateTime(2025, month, 1)).NumberFormat("mmm yyyy");
            sheet.Cell(month + 1, 2).Value(month * 10);
        }
        sheet.AddChart(OfficeChartType.ColumnClustered, "A1:B4", new ExcelChartOptions { Row = 6, Column = 1 });

        string svg = System.Text.Encoding.UTF8.GetString(sheet.Range("A6:J28").ToImage(new ExcelImageExportOptions { Format = OfficeImageExportFormat.Svg }).Bytes);

        Assert.Contains(">Feb 2025<", svg);
        Assert.DoesNotContain("45689", svg);
    }

    private static ExcelDocument EditStylesheet(ExcelDocument document, Action<DocumentFormat.OpenXml.Spreadsheet.Stylesheet> edit) =>
        SdkPackageSnapshot.EditAndLoad(document, package => edit(package.WorkbookPart!.WorkbookStylesPart!.Stylesheet!));
}
