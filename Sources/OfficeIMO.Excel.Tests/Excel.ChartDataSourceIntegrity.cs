using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.Drawing;
using OfficeIMO.Excel;
using Xunit;
using A = DocumentFormat.OpenXml.Drawing;
using C = DocumentFormat.OpenXml.Drawing.Charts;
using S = DocumentFormat.OpenXml.Spreadsheet;

namespace OfficeIMO.Tests;

public sealed class ExcelChartDataSourceIntegrityTests {
    // Excel counts 1, 2, 3 and so on when the cells of X values hold text, whatever the chart's cache says.
    [Theory]
    [InlineData(ExcelFileFormat.Xlsx)]
    [InlineData(ExcelFileFormat.Xls)]
    public void ScatterXValuesAreNumbersInTheirCells(ExcelFileFormat format) {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelChart chart = document.AddSheet("Summary").AddChart(OfficeChartType.Scatter, Trial(1D, 2D, 4D));
        Assert.Equal(new[] { 1D, 2D, 4D }, XCells(document));

        chart.UpdateData(Trial(1.5D, 7D, 9D, 12D));
        using ExcelDocument reopened = ExcelDocument.Load(new MemoryStream(document.ToBytes(new ExcelSaveOptions { Format = format })));
        Assert.Equal(new[] { 1.5D, 7D, 9D, 12D }, XCells(reopened));

        static OfficeChartData Trial(params double[] x) => new(x.Select(value => value.ToString(System.Globalization.CultureInfo.InvariantCulture)),
            new[] { new OfficeSeries("Trial", x.Select(value => value * 2D)) { XValues = x } });

        static double[] XCells(ExcelDocument document) {
            using var snapshot = SdkPackageSnapshot.Open(document);
            string formula = ChartPart(snapshot.WorkbookPart).ChartSpace.Descendants<C.XValues>().Single().NumberReference!.Formula!.Text;
            var sheet = snapshot.WorkbookPart.Workbook!.Descendants<S.Sheet>().Single(item => formula.Contains(item.Name!.Value!, StringComparison.Ordinal));
            Assert.True(ExcelA1.TryParseRange(formula.Substring(formula.LastIndexOf('!') + 1).Replace("$", string.Empty), out int first, out _, out int last, out _));
            return ((WorksheetPart)snapshot.WorkbookPart.GetPartById(sheet.Id!)).Worksheet!.Descendants<S.Row>()
                .Where(row => row.RowIndex!.Value >= first && row.RowIndex.Value <= last)
                .Select(row => {
                    S.Cell cell = row.Elements<S.Cell>().First();
                    Assert.True(cell.DataType == null || cell.DataType.Value == S.CellValues.Number);
                    return double.Parse(cell.CellValue!.Text, System.Globalization.CultureInfo.InvariantCulture);
                }).ToArray();
        }
    }

    [Fact]
    public void ScatterLabelsStayTextBesideTheXValuesOfTheirSeries() {
        using ExcelDocument document = ExcelDocument.Create();
        document.AddSheet("Summary").AddChart(OfficeChartType.Scatter,
            new OfficeChartData(new[] { "Start" }, new[] { new OfficeSeries("Trial", new[] { 3D }) { XValues = new[] { 0D } } }));

        using var snapshot = SdkPackageSnapshot.Open(document);
        C.XValues x = ChartPart(snapshot.WorkbookPart).ChartSpace.Descendants<C.XValues>().Single();
        Assert.Equal("0", Assert.Single(x.NumberLiteral!.Elements<C.NumericPoint>()).NumericValue!.Text);

        // The chart finds its cells again after a reload, although the X values don't refer to them.
        using ExcelDocument reopened = ExcelDocument.Load(new MemoryStream(document.ToBytes()));
        reopened.Sheets[0].Charts.Single().UpdateData(new OfficeChartData(new[] { "5" }, new[] { new OfficeSeries("Trial", new[] { 6D }) { XValues = new[] { 5D } } }));
        using var updated = SdkPackageSnapshot.Open(reopened);
        Assert.EndsWith("!$A$2:$A$2", ChartPart(updated.WorkbookPart).ChartSpace.Descendants<C.XValues>().Single().NumberReference!.Formula!.Text);
    }

    [Fact]
    public void StockSeriesKeepTheLineAndMarkerTheyAreGiven() {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelChart chart = document.AddSheet("Summary").AddChart(OfficeChartType.Stock, new OfficeChartData(new[] { "Mon" }, new[] {
            new OfficeSeries("Open", new[] { 1D }) { Color = OfficeColor.FromRgb(0x12, 0x34, 0x56) },
            new OfficeSeries("High", new[] { 4D }) { StrokeWidth = OfficeLength.Points(3) },
            new OfficeSeries("Low", new[] { 0D }) { MarkerShape = OfficeChartMarkerShape.Diamond },
            new OfficeSeries("Close", new[] { 2D }) { SeriesStyle = new OfficeChartPointStyle(outlineColor: OfficeColor.FromRgb(0x65, 0x43, 0x21)) } }));

        Assert.Equal(new[] { "123456/none", "38100/none", "noFill/diamond", "654321/none" }, Look(document));

        // The marker of the closing value moves only where nobody chose one.
        chart.UpdateData(Prices("High", "Low", "Close"));
        Assert.Equal(new[] { "123456/none", "38100/none", "noFill/diamond" }, Look(document));
    }

    [Fact]
    public void TheCloseMarkerFollowsTheNumberOfStockSeries() {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelChart chart = document.AddSheet("Summary").AddChart(OfficeChartType.Stock, Prices("Open", "High", "Low", "Close"));

        chart.UpdateData(Prices("High", "Low", "Close"));
        Assert.Equal(new[] { "noFill/none", "noFill/none", "noFill/dash" }, Look(document));
        chart.UpdateData(Prices("Open", "High", "Low", "Close"));
        Assert.Equal(Enumerable.Repeat("noFill/none", 4), Look(document));
        Assert.Empty(document.ValidateDocument());
    }

    private static OfficeChartData Prices(params string[] names) => new(new[] { "Mon" }, names.Select((name, index) => new OfficeSeries(name, new[] { 5D + index })));

    private static string[] Look(ExcelDocument document) {
        using var snapshot = SdkPackageSnapshot.Open(document);
        return ChartPart(snapshot.WorkbookPart).ChartSpace.Descendants<C.LineChartSeries>().Select(series => {
            A.Outline line = series.GetFirstChild<C.ChartShapeProperties>()!.GetFirstChild<A.Outline>()!;
            string look = line.GetFirstChild<A.NoFill>() != null ? "noFill" : line.Descendants<A.RgbColorModelHex>().FirstOrDefault()?.Val?.Value ?? line.Width!.InnerText!;
            return look + "/" + series.GetFirstChild<C.Marker>()!.Symbol!.Val!.InnerText;
        }).ToArray();
    }

    [Theory]
    [InlineData(3)]
    [InlineData(4)]
    public void NewStockSeriesHaveNoLine(int count) {
        using ExcelDocument document = ExcelDocument.Create();
        document.AddSheet("Summary").AddChart(OfficeChartType.Stock, new OfficeChartData(new[] { "Mon", "Tue" },
            new[] { "Open", "High", "Low", "Close" }.Skip(4 - count).Select((name, index) => new OfficeSeries(name, new[] { 10D + index, 12D + index }))));

        using var snapshot = SdkPackageSnapshot.Open(document);
        C.LineChartSeries[] series = ChartPart(snapshot.WorkbookPart).ChartSpace.Descendants<C.StockChart>().Single().Elements<C.LineChartSeries>().ToArray();
        Assert.Equal(count, series.Length);
        Assert.All(series, item => Assert.Single(item.GetFirstChild<C.ChartShapeProperties>()!.GetFirstChild<A.Outline>()!.Elements<A.NoFill>()));
        // Nothing else marks the closing value of a high-low-close chart.
        Assert.Equal(Enumerable.Repeat("none", count - 1).Append(count == 3 ? "dash" : "none"),
            series.Select(item => item.GetFirstChild<C.Marker>()!.Symbol!.Val!.InnerText));
        Assert.Empty(document.ValidateDocument());
    }

    [Theory]
    [InlineData(OfficeChartType.ColumnClustered)]
    [InlineData(OfficeChartType.Line)]
    [InlineData(OfficeChartType.Area)]
    [InlineData(OfficeChartType.Pie)]
    public void Update_ReplacesNumericCategoriesAndRestoresMissingValuesInSchemaOrder(OfficeChartType kind) {
        using ExcelDocument original = ExcelDocument.Create();
        // The reloaded chart no longer carries the range it was created from, so pass it explicitly.
        ExcelChartDataRange dataRange = original.AddSheet("Summary").AddChart(kind, Data(kind), new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 6 }).DataRange!;
        using ExcelDocument document = SdkPackageSnapshot.EditAndLoad(original, package => {
            var part = ChartPart(package.WorkbookPart!);
            var series = part.ChartSpace.Descendants<OpenXmlCompositeElement>().Single(e => e.LocalName == "ser");
            series.AddChild(new C.SeriesText(new C.NumericValue { Text = "Literal title" }), true);
            series.AddChild(new C.CategoryAxisData(new C.NumberLiteral(new C.FormatCode { Text = "General" },
                new C.PointCount { Val = 2 }, new C.NumericPoint { Index = 0, NumericValue = new C.NumericValue { Text = "1" } },
                new C.NumericPoint { Index = 1, NumericValue = new C.NumericValue { Text = "2" } })), true);
            series.RemoveAllChildren<C.Values>();
            if (kind == OfficeChartType.Line) series.AddChild(new C.Smooth { Val = false }, true);
            part.ChartSpace.Save();
        });
        Assert.Empty(document.ValidateDocument());
        document.Sheets[0].Charts.Single().UpdateData(Data(kind), dataRange);
        using (var snapshot = SdkPackageSnapshot.Open(document)) {
            var series = ChartPart(snapshot.WorkbookPart).ChartSpace.Descendants<OpenXmlCompositeElement>().Single(e => e.LocalName == "ser");
            Assert.Single(series.GetFirstChild<C.SeriesText>()!.ChildElements);
            Assert.Single(series.GetFirstChild<C.CategoryAxisData>()!.ChildElements);
            Assert.NotNull(series.GetFirstChild<C.CategoryAxisData>()!.GetFirstChild<C.StringReference>());
            Assert.NotNull(series.GetFirstChild<C.Values>()!.GetFirstChild<C.NumberReference>());
        }
        AssertValidAfterReopen(document);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ScatterUpdate_ReplacesStringXChoiceAndRestoresSourcesBeforeTrailingMetadata(bool missingX) {
        using ExcelDocument original = ExcelDocument.Create();
        // The reloaded chart no longer carries the range it was created from, so pass it explicitly.
        ExcelChartDataRange dataRange = original.AddSheet("Summary").AddChart(OfficeChartType.Scatter, Data(OfficeChartType.Scatter), new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 6 }).DataRange!;
        using ExcelDocument document = SdkPackageSnapshot.EditAndLoad(original, package => {
            var part = ChartPart(package.WorkbookPart!);
            var series = part.ChartSpace.Descendants<C.ScatterChartSeries>().Single();
            series.AddChild(new C.SeriesText(new C.NumericValue { Text = "Literal title" }), true);
            series.RemoveAllChildren<C.XValues>();
            if (!missingX) series.AddChild(new C.XValues(new C.StringLiteral(new C.PointCount { Val = 2 },
                new C.StringPoint { Index = 0, NumericValue = new C.NumericValue { Text = "1" } },
                new C.StringPoint { Index = 1, NumericValue = new C.NumericValue { Text = "2" } })), true);
            series.RemoveAllChildren<C.YValues>();
            series.AddChild(new C.Smooth { Val = false }, true);
            series.AddChild(new C.ScatterSerExtensionList(), true);
            part.ChartSpace.Save();
        });
        Assert.Empty(document.ValidateDocument());
        document.Sheets[0].Charts.Single().UpdateData(Data(OfficeChartType.Scatter), dataRange);
        using (var snapshot = SdkPackageSnapshot.Open(document)) {
            var series = ChartPart(snapshot.WorkbookPart).ChartSpace.Descendants<C.ScatterChartSeries>().Single();
            Assert.Single(series.GetFirstChild<C.SeriesText>()!.ChildElements);
            Assert.Single(series.GetFirstChild<C.XValues>()!.ChildElements);
            Assert.NotNull(series.GetFirstChild<C.XValues>()!.GetFirstChild<C.NumberReference>());
            Assert.NotNull(series.GetFirstChild<C.YValues>()!.GetFirstChild<C.NumberReference>());
            Assert.Equal("extLst", series.LastChild!.LocalName);
        }
        AssertValidAfterReopen(document);
    }

    [Fact]
    public void Save_WithEvaluatedFormulas_StoresTheResultsInTheChart() {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet inputs = document.AddSheet("Inputs");
        inputs.CellValue(1, 1, 85);
        ExcelSheet sheet = document.AddSheet("Plan");
        sheet.CellValue(1, 1, "Scenario");
        sheet.CellValue(1, 2, "Revenue");
        for (int row = 2; row <= 4; row++) {
            sheet.CellValue(row, 1, "Pending");
            sheet.CellValue(row, 2, 0);
        }
        // The chart is created first, while the cells still hold their placeholders.
        sheet.AddChart(OfficeChartType.ColumnClustered, "A1:B4", new ExcelChartOptions { Row = 6, Column = 1 });
        sheet.CellFormula(2, 1, "UPPER(\"low\")");
        sheet.CellFormula(2, 2, "800*Inputs!A1");
        sheet.CellFormula(3, 2, "1/0");
        sheet.CellFormula(4, 2, "IF(TRUE,\"\",1)");

        using var stream = new MemoryStream();
        document.Save(stream, new ExcelSaveOptions { EvaluateFormulasBeforeSave = true });
        stream.Position = 0;
        var package = DocumentFormat.OpenXml.Packaging.SpreadsheetDocument.Open(stream, false);
        var series = ChartPart(package.WorkbookPart!).ChartSpace.Descendants<C.BarChartSeries>().Single();

        Assert.Equal(new[] { "LOW", "Pending", "Pending" }, series.Descendants<C.StringPoint>()
            .Where(point => point.Ancestors<C.CategoryAxisData>().Any()).Select(point => point.NumericValue!.Text));
        // An error leaves a gap, and text is plotted as zero, as in Excel.
        Assert.Equal(new[] { (0U, "68000"), (2U, "0") }, series.GetFirstChild<C.Values>()!.Descendants<C.NumericPoint>()
            .Select(point => (point.Index!.Value, point.NumericValue!.Text)));
        package.Dispose();

        stream.Position = 0;
        using ExcelDocument loaded = ExcelDocument.Load(stream);
        loaded["Inputs"].CellValue(1, 1, 90);
        loaded.Calculate();
        using SdkPackageSnapshot recalculated = SdkPackageSnapshot.Open(loaded);
        Assert.Equal("72000", ChartPart(recalculated.WorkbookPart).ChartSpace.Descendants<C.Values>().Single()
            .Descendants<C.NumericPoint>().First().NumericValue!.Text);
    }

    // Hidden cells are left out before the axis takes as many names as it has values, and a range far larger than any chart is not listed.
    [Theory]
    [InlineData("$A$20:$A$23", "B,C,D")]
    [InlineData("$A$20:$XFD$65555", null)]
    public void HiddenNamesAreLeftOutBeforeTheAxisTakesItsPart(string names, string? expected) {
        using ExcelDocument original = ExcelDocument.Create();
        ExcelSheet sheet = original.AddSheet("Data");
        for (int index = 0; index < 4; index++) sheet.CellValue(20 + index, 1, ((char)('A' + index)).ToString());
        for (int index = 0; index < 3; index++) sheet.CellValue(30 + index, 3, index + 1);
        original.AddSheet("Summary").AddChart(OfficeChartType.ColumnClustered, new OfficeChartData(new[] { "x", "y", "z" },
            new[] { new OfficeSeries("Sum", new[] { 1d, 2d, 3d }) }), new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 6 });
        sheet.SetRowHidden(20, true);
        using ExcelDocument document = SdkPackageSnapshot.EditAndLoad(original, package => {
            var part = ChartPart(package.WorkbookPart!);
            part.ChartSpace.Descendants<C.CategoryAxisData>().Single().Descendants<C.Formula>().Single().Text = "Data!" + names;
            part.ChartSpace.Descendants<C.Values>().Single().Descendants<C.Formula>().Single().Text = "Data!$C$30:$C$32";
            part.ChartSpace.Save();
        });

        Assert.True(document.Sheets[1].Charts.Single().TryGetOfficeSnapshot(out OfficeChartSnapshot? snapshot));
        Assert.Equal(expected ?? "x,y,z", string.Join(",", snapshot!.Data.Categories));
    }

    // The cells of a pivot table end with a total, which its chart leaves out of its stored points. Only the names of the first series
    // are read. Without stored points only the cells are left.
    [Theory]
    [InlineData("all", "North,South")]
    [InlineData("not the names of the second series", "North,South")]
    [InlineData("none", "North,South,Grand Total")]
    [InlineData("empty lists", "North,South,Grand Total")]
    public void PivotChartPlotsItsStoredPoints(string stored, string expected) {
        using ExcelDocument original = ExcelDocument.Create();
        original.AddSheet("Summary").AddChart(OfficeChartType.ColumnClustered, new OfficeChartData(new[] { "North", "South", "Grand Total" },
            new[] { new OfficeSeries("Sum", new[] { 1d, 2d, 3d }), new OfficeSeries("Count", new[] { 1d, 2d, 3d }) }), new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 6 });
        using ExcelDocument document = SdkPackageSnapshot.EditAndLoad(original, package => {
            var part = ChartPart(package.WorkbookPart!);
            part.ChartSpace.InsertBefore(new C.PivotSource(new C.PivotTableName { Text = "[Book.xlsx]Summary!PivotTable1" }, new C.FormatId { Val = 0U }), part.ChartSpace.GetFirstChild<C.Chart>());
            foreach (OpenXmlElement cache in part.ChartSpace.Descendants().Where(item => item.LocalName is "strCache" or "numCache").ToArray()) {
                if (cache.Ancestors<C.SeriesText>().Any()) continue;
                if (stored == "none" || stored != "all" && cache.Ancestors<C.CategoryAxisData>().Any() &&
                        cache.Ancestors<C.BarChartSeries>().Single().Index!.Val!.Value == 1U) {
                    cache.Remove();
                    continue;
                }
                if (stored == "empty lists") {
                    cache.RemoveAllChildren();
                    continue;
                }
                cache.Elements<C.PointCount>().Single().Val = 2U;
                cache.LastChild!.Remove();
            }
            part.ChartSpace.Save();
        });

        Assert.True(document.Sheets[0].Charts.Single().TryGetOfficeSnapshot(out OfficeChartSnapshot? snapshot));
        Assert.Equal(expected, string.Join(",", snapshot!.Data.Categories));
        Assert.All(snapshot.Data.Series, series => Assert.Equal(Enumerable.Range(1, snapshot.Data.Categories.Count).Select(value => (double)value), series.Values));
    }

    // A chart object kept since its creation and one of the reopened file read the same points: the stored ones, without those of hidden rows.
    [Fact]
    public void PivotChartReadsTheSamePointsBeforeAndAfterReopening() {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Summary");
        ExcelChart kept = sheet.AddChart(OfficeChartType.ColumnClustered, new OfficeChartData(new[] { "North", "South", "West" },
            new[] { new OfficeSeries("Sum", new[] { 1d, 2d, 3d }) }), new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 6 });
        kept.SetPivotSource("PivotTable1");
        ExcelChartDataRange range = kept.DataRange!;
        ExcelSheet source = document[range.SheetName];
        source.CellValue(range.StartRow + 1, range.StartColumn + 1, 9d);
        source.SetRowHidden(range.StartRow + 2, true);
        using var stream = new MemoryStream();
        document.Save(stream);
        stream.Position = 0;
        using ExcelDocument reopened = ExcelDocument.Load(stream);

        foreach (ExcelChart chart in new[] { kept, reopened["Summary"].Charts.Single() }) {
            Assert.True(chart.TryGetOfficeSnapshot(out OfficeChartSnapshot? snapshot));
            Assert.Equal(new[] { "North", "West" }, snapshot!.Data.Categories);
            Assert.Equal(new[] { 1d, 3d }, snapshot.Data.Series.Single().Values);
        }
    }

    // Excel stores these on every chart it creates, and none of them changes what is drawn.
    [Fact]
    public void OrdinaryFormattingOfExcelIsNotReportedAsAnApproximation() {
        using ExcelDocument original = ExcelDocument.Create();
        original.AddSheet("Summary").AddChart(OfficeChartType.ColumnClustered, Data(OfficeChartType.ColumnClustered), new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 6 });
        using ExcelDocument document = SdkPackageSnapshot.EditAndLoad(original, package => {
            var part = ChartPart(package.WorkbookPart!);
            static C.ChartShapeProperties Lined() => new(new A.NoFill(), new A.Outline(new A.SolidFill(new A.RgbColorModelHex { Val = "D9D9D9" }),
                new A.Round()) { Width = 9525 }, new A.EffectList());
            foreach (OpenXmlCompositeElement axis in part.ChartSpace.Descendants<OpenXmlCompositeElement>().Where(item => item is C.ValueAxis or C.CategoryAxis).ToArray()) {
                axis.RemoveAllChildren<C.ChartShapeProperties>();
                axis.RemoveAllChildren<C.MajorGridlines>();
                axis.RemoveAllChildren<C.TextProperties>();
                if (axis is C.ValueAxis) axis.AddChild(new C.MajorGridlines(Lined()), true);
                axis.AddChild(Lined(), true);
                axis.AddChild(new C.TextProperties(new A.BodyProperties(), new A.ListStyle(), new A.Paragraph(new A.ParagraphProperties(new A.DefaultRunProperties(
                    new A.LatinFont { Typeface = "+mn-lt" }, new A.EastAsianFont { Typeface = "+mn-ea" }, new A.ComplexScriptFont { Typeface = "+mn-cs" }) { FontSize = 900 }))), true);
            }
            part.ChartSpace.Save();
        });

        OfficeImageExportResult image = document.Sheets[0].Charts.Single().ToImage(new OfficeChartImageExportOptions { Format = OfficeImageExportFormat.Svg });
        Assert.DoesNotContain(image.Diagnostics, item => item.Message.Contains("only partially represented", StringComparison.Ordinal));
    }

    private static DocumentFormat.OpenXml.Packaging.ChartPart ChartPart(DocumentFormat.OpenXml.Packaging.WorkbookPart workbook) =>
        workbook.WorksheetParts.Single(p => p.DrawingsPart != null).DrawingsPart!.ChartParts.Single();

    private static OfficeChartData Data(OfficeChartType kind) => new OfficeChartData(new[] { "1", "2" },
        new[] { new OfficeSeries("Updated", new[] { 5d, 6d }) {
            ChartType = kind,
            AxisGroup = OfficeChartAxisGroup.Primary
        } });

    private static void AssertValidAfterReopen(ExcelDocument document) {
        Assert.Empty(document.ValidateDocument());
        using var stream = new MemoryStream();
        document.Save(stream);
        stream.Position = 0;
        using ExcelDocument reopened = ExcelDocument.Load(stream);
        Assert.Empty(reopened.ValidateDocument());
    }
}
