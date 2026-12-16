using OfficeIMO.Drawing;
using OfficeIMO.Word;
using Xunit;
using C = DocumentFormat.OpenXml.Drawing.Charts;
using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.TestSupport.OpenXml;
using OfficeIMO.Core.Internal.OpenXml;

namespace OfficeIMO.Tests;

public sealed class WordChartWorkbookBindingsTests {
    [Theory]
    [InlineData(OfficeChartType.Line)]
    [InlineData(OfficeChartType.Scatter)]
    [InlineData(OfficeChartType.Radar)]
    public void SharedUpdate_PreservesDivergentNativeFillAndLineWhenColorIsUnspecified(OfficeChartType kind) {
        using WordDocument document = WordDocument.Create();
        var original = new OfficeChartData(new[] { "A", "B" }, new[] {
            new OfficeSeries("Values", new[] { 1d, 2d }) {
                XValues = kind == OfficeChartType.Scatter ? new[] { 1d, 2d } : null
            } });
        WordChart chart = document.AddChart(kind,original);
        string before = string.Empty;
        WordChartXml.Edit(document, chart, space => {
            var series = space.Descendants()
                .OfType<DocumentFormat.OpenXml.OpenXmlCompositeElement>().Single(element => element.LocalName == "ser");
            C.ChartShapeProperties properties = series.GetFirstChild<C.ChartShapeProperties>()!;
            properties.GetFirstChild<DocumentFormat.OpenXml.Drawing.SolidFill>()?.Remove();
            properties.AddChild(new DocumentFormat.OpenXml.Drawing.SolidFill(
                new DocumentFormat.OpenXml.Drawing.RgbColorModelHex { Val = "00AA00" }), true);
            var outline = properties.GetFirstChild<DocumentFormat.OpenXml.Drawing.Outline>()!;
            outline.GetFirstChild<DocumentFormat.OpenXml.Drawing.SolidFill>()?.Remove();
            outline.AddChild(new DocumentFormat.OpenXml.Drawing.SolidFill(
                new DocumentFormat.OpenXml.Drawing.RgbColorModelHex { Val = "AA0000" }), true);
            before = properties.OuterXml;
        });
        var replacement = new OfficeChartData(original.Categories, new[] {
            new OfficeSeries("Updated", new[] { 3d, 4d }) {
                XValues = kind == OfficeChartType.Scatter ? new[] { 1d, 2d } : null
            } });
        chart.Data(kind, replacement);
        Assert.Equal(before, WordChartXml.Read(chart).Descendants()
            .OfType<DocumentFormat.OpenXml.OpenXmlCompositeElement>().Single(element => element.LocalName == "ser")
            .GetFirstChild<C.ChartShapeProperties>()!.OuterXml);
    }

    [Fact]
    public void SharedPieAuthoringRejectsMultipleSeriesInsteadOfSilentlyOmittingOneInSnapshots() {
        using WordDocument document = WordDocument.Create();
        var data = new OfficeChartData(new[] { "A", "B" }, new[] {
            new OfficeSeries("First", new[] { 1d, 2d }),
            new OfficeSeries("Second", new[] { 3d, 4d }) });
        Assert.Throws<System.NotSupportedException>(() => document.AddChart(OfficeChartType.Pie,data));
        var doughnut = document.AddChart(OfficeChartType.Doughnut,data);
        Assert.Equal(2, WordChartXml.Read(doughnut).Descendants<C.PieChartSeries>().Count());
    }

    [Fact]
    public void ScatterWorkbook_StoresOnlyActualPointsInUnequalLengthSeries() {
        var data = new OfficeChartData(new[] { "1", "2", "3" }, new[] {
            new OfficeSeries("Long", new[] { 4d, 5d, 6d }) { XValues = new[] { 1d, 2d, 3d } },
            new OfficeSeries("Short", new[] { 7d }) { XValues = new[] { 8d } } });
        byte[] bytes = OfficeIMO.OpenXml.Internal.OfficeOpenXmlChartWriter.BuildScatterWorkbook(data);
        using var stream = new MemoryStream(bytes);
        using var workbook = SpreadsheetDocument.Open(stream, false);
        var rows = workbook.WorkbookPart!.WorksheetParts.Single().Worksheet.GetFirstChild<DocumentFormat.OpenXml.Spreadsheet.SheetData>()!
            .Elements<DocumentFormat.OpenXml.Spreadsheet.Row>().ToArray();
        Assert.Equal(new[] { 4, 4, 2, 2 }, rows.Select(row => row.Elements<DocumentFormat.OpenXml.Spreadsheet.Cell>().Count()));
        Assert.Equal(new[] { "A2", "B2", "C2", "D2" }, rows[1].Elements<DocumentFormat.OpenXml.Spreadsheet.Cell>().Select(cell => cell.CellReference!.Value));
        Assert.Equal(new[] { "A4", "B4" }, rows[3].Elements<DocumentFormat.OpenXml.Spreadsheet.Cell>().Select(cell => cell.CellReference!.Value));
        Assert.Equal("6", rows[3].Elements<DocumentFormat.OpenXml.Spreadsheet.Cell>().Last().CellValue!.Text);
    }
    [Fact]
    public void SharedUpdate_PreservesNativeCombinationLayerOrder() {
        using var document = WordDocument.Create();
        var data = new OfficeChartData(new[] { "A", "B" }, new[] {
            new OfficeSeries("Columns", new[] { 3d, 4d }),
            new OfficeSeries("Line", new[] { 1d, 2d }) { ShowMarkers = true, ChartType = OfficeChartType.Line } });
        var chart = document.AddChart(OfficeChartType.ColumnClustered,data);
        WordChartXml.Edit(document, chart, space => {
            var plot = space.GetFirstChild<C.Chart>()!.PlotArea!;
            var line = plot.GetFirstChild<C.LineChart>()!;
            line.Remove(); plot.InsertBefore(line, plot.GetFirstChild<C.BarChart>());
        });
        chart.Data(OfficeChartType.ColumnClustered, data);
        Assert.Equal(new[] { "lineChart", "barChart" }, WordChartXml.Read(chart).GetFirstChild<C.Chart>()!.PlotArea!.ChildElements
            .Where(element => element.LocalName.EndsWith("Chart", System.StringComparison.Ordinal)).Select(element => element.LocalName));
        Assert.Empty(document.ValidateDocument());
    }
    [Theory]
    [InlineData(0)]
    [InlineData(1)]
    [InlineData(2)]
    public void SharedUpdate_RejectsIncompleteErrorBarCachesBeforeMutation(int missing) {
        using var document = WordDocument.Create();
        var chart = document.AddChart(OfficeChartType.Line,Data());
        var cache = new C.NumberingCache(new C.PointCount { Val = 2 },
            new C.NumericPoint { Index = 0, NumericValue = new C.NumericValue { Text = "0.5" } },
            new C.NumericPoint { Index = 1, NumericValue = new C.NumericValue { Text = "1.5" } });
        if (missing == 0) cache.Elements<C.NumericPoint>().Last().Remove();
        else if (missing == 1) cache.Elements<C.NumericPoint>().Last().NumericValue!.Remove();
        else cache.Elements<C.NumericPoint>().Last().NumericValue!.Text = "NaN";
        WordChartXml.Edit(document, chart, space => space.Descendants<C.LineChartSeries>().Single().AddChild(new C.ErrorBars(
            new C.ErrorBarType { Val = C.ErrorBarValues.Both }, new C.ErrorBarValueType { Val = C.ErrorValues.Custom },
            new C.Plus(new C.NumberReference(new C.Formula { Text = "Sheet1!$Z$2:$Z$3" }, cache))), true));
        byte[] workbook = Workbook(document, chart);
        string before = WordChartXml.Read(chart).OuterXml;
        Assert.Throws<System.NotSupportedException>(() => chart.Data(OfficeChartType.Line, Data()));
        Assert.Equal(before, WordChartXml.Read(chart).OuterXml);
        Assert.Equal(workbook, Workbook(document, chart));
    }

    [Theory]
    [InlineData(1)]
    [InlineData(3)]
    public void SharedUpdate_RejectsErrorBarCachesWithDifferentReplacementLengthBeforeMutation(int replacementCount) {
        using WordDocument document = WordDocument.Create();
        var chart = document.AddChart(OfficeChartType.Line,Data());
        WordChartXml.Edit(document, chart, space => space.Descendants<C.LineChartSeries>().Single().AddChild(new C.ErrorBars(
            new C.ErrorBarType { Val = C.ErrorBarValues.Both }, new C.ErrorBarValueType { Val = C.ErrorValues.Custom },
            new C.Plus(new C.NumberReference(new C.Formula { Text = "Sheet1!$Z$2:$Z$3" },
                new C.NumberingCache(new C.PointCount { Val = 2 },
                    new C.NumericPoint { Index = 0, NumericValue = new C.NumericValue { Text = "0.5" } },
                    new C.NumericPoint { Index = 1, NumericValue = new C.NumericValue { Text = "1.5" } })))), true));
        byte[] workbook = Workbook(document, chart);
        string before = WordChartXml.Read(chart).OuterXml;
        var replacement = new OfficeChartData(Enumerable.Range(0, replacementCount).Select(index => $"C{index}"),
            new[] { new OfficeSeries("Updated", Enumerable.Range(0, replacementCount).Select(index => (double)index)) });
        Assert.Throws<System.NotSupportedException>(() => chart.Data(OfficeChartType.Line, replacement));
        Assert.Equal(before, WordChartXml.Read(chart).OuterXml);
        Assert.Equal(workbook, Workbook(document, chart));
    }

    [Fact]
    public void ScatterGrowth_PreservesExistingPointMetadataWithoutCopyingItToNewSeries() {
        using var document = WordDocument.Create();
        var styled = Data().Series.Single() with { PointStyles = new OfficeChartPointStyle?[] { new(OfficeColor.White), null } };
        var chart = document.AddChart(OfficeChartType.Scatter,new OfficeChartData(Data().Categories, new[] { styled }));
        WordChartXml.Edit(document, chart, space => space.Descendants<C.ScatterChartSeries>().Single().AddChild(new C.DataLabels(new C.DataLabel(new C.Index { Val = 0 },
            (C.ChartText)Title("Original point").GetFirstChild<C.ChartText>()!.CloneNode(true)), new C.ShowValue { Val = false }), true));
        Assert.Empty(document.ValidateDocument());
        chart.Data(OfficeChartType.Scatter, new OfficeChartData(Data().Categories, new[] { styled,
            new OfficeSeries("Added", new[] { 3d, 4d }) { XValues = new[] { 1d, 2d } } }));
        var series = WordChartXml.Read(chart).Descendants<C.ScatterChartSeries>().ToArray();
        Assert.Single(series[0].Elements<C.DataPoint>());
        Assert.Single(series[0].Elements<C.DataLabels>());
        Assert.Empty(series[1].Elements<C.DataPoint>());
        Assert.Empty(series[1].Elements<C.DataLabels>());
        Assert.Empty(document.ValidateDocument());
    }

    [Fact]
    public void ScatterGrowth_PreservesExistingErrorBarsWithoutCopyingMagnitudeDataToNewSeries() {
        using WordDocument document = WordDocument.Create();
        var chart = document.AddChart(OfficeChartType.Scatter,Data());
        WordChartXml.Edit(document, chart, space => space.Descendants<C.ScatterChartSeries>().Single().AddChild(new C.ErrorBars(new C.ErrorDirection { Val = C.ErrorBarDirectionValues.Y },
            new C.ErrorBarType { Val = C.ErrorBarValues.Both }, new C.ErrorBarValueType { Val = C.ErrorValues.Custom },
            new C.Plus(new C.NumberReference(new C.Formula { Text = "Sheet1!$Z$2:$Z$3" },
                new C.NumberingCache(new C.FormatCode { Text = "General" }, new C.PointCount { Val = 2 },
                    new C.NumericPoint { Index = 0, NumericValue = new C.NumericValue { Text = "0.5" } },
                    new C.NumericPoint { Index = 1, NumericValue = new C.NumericValue { Text = "1.5" } })))), true));
        Assert.Empty(document.ValidateDocument());
        chart.Data(OfficeChartType.Scatter, new OfficeChartData(Data().Categories, new[] {
            Data().Series.Single(), new OfficeSeries("Added", new[] { 3d, 4d }) { XValues = new[] { 1d, 2d } } }));
        var series = WordChartXml.Read(chart).Descendants<C.ScatterChartSeries>().ToArray();
        Assert.Single(series[0].Elements<C.ErrorBars>());
        Assert.Empty(series[1].Elements<C.ErrorBars>());
        Assert.DoesNotContain(series[0].Descendants<C.NumberReference>(), reference => reference.Parent is C.Plus);
        Assert.Empty(document.ValidateDocument());
    }

    [Fact]
    public void SharedUpdate_RejectsUnqualifiedWorkbookExtensionBeforeChangingChartOrWorkbook() {
        using WordDocument document = WordDocument.Create();
        var chart = document.AddChart(OfficeChartType.Line,Data());
        var extension = new C.ChartSpaceExtension { Uri = "urn:producer:label-range" };
        var range = new DocumentFormat.OpenXml.OpenXmlUnknownElement("p", "labelRange", "urn:producer:labels");
        range.InnerXml = "<p:f xmlns:p=\"urn:producer:labels\">Sheet1!$Z$1:$Z$2</p:f>";
        extension.Append(range);
        WordChartXml.Edit(document, chart, space => space.AddChild(new C.ChartSpaceExtensionList(extension), true));
        byte[] workbookBefore = Workbook(document, chart);
        string before = WordChartXml.Read(chart).OuterXml;
        Assert.Throws<System.NotSupportedException>(() => chart.Data(OfficeChartType.Line, Data()));
        Assert.Equal(before, WordChartXml.Read(chart).OuterXml);
        Assert.Equal(workbookBefore, Workbook(document, chart));
    }

    [Fact]
    public void SharedUpdate_MaterializesWorkbookLinkedCustomLabelsAndErrorBars() {
        using WordDocument document = WordDocument.Create();
        var chart = document.AddChart(OfficeChartType.Line,Data());
        WordChartXml.Edit(document, chart, space => {
            var edited = space.Descendants<C.LineChartSeries>().Single();
            edited.AddChild(new C.DataLabels(new C.DataLabel(new C.Index { Val = 0 }, Title("Custom label").ChartText!.CloneNode(true))), true);
            edited.AddChild(new C.ErrorBars(new C.ErrorBarType { Val = C.ErrorBarValues.Both },
                new C.ErrorBarValueType { Val = C.ErrorValues.Custom }, new C.Plus(new C.NumberReference(
                    new C.Formula { Text = "Sheet1!$Z$2:$Z$3" }, new C.NumberingCache(new C.FormatCode { Text = "General" },
                        new C.PointCount { Val = 2 }, new C.NumericPoint { Index = 0, NumericValue = new C.NumericValue { Text = "0.5" } },
                        new C.NumericPoint { Index = 1, NumericValue = new C.NumericValue { Text = "1.5" } })))), true);
        });
        Assert.Empty(document.ValidateDocument());
        chart.Data(OfficeChartType.Line, Data());
        var series = WordChartXml.Read(chart).Descendants<C.LineChartSeries>().Single();
        Assert.Equal("Custom label", series.Descendants<C.DataLabel>().Single().GetFirstChild<C.ChartText>()!.InnerText);
        var plus = series.Descendants<C.Plus>().Single();
        Assert.Null(plus.GetFirstChild<C.NumberReference>());
        Assert.Equal(new[] { "0.5", "1.5" }, plus.Descendants<C.NumericPoint>().Select(point => point.NumericValue!.Text));
        Assert.Empty(document.ValidateDocument());
    }

    [Fact]
    public void SharedUpdate_RejectsUncachedLinkedTextBeforeChangingChartOrWorkbook() {
        using WordDocument document = WordDocument.Create();
        var chart = document.AddChart(OfficeChartType.Line,Data());
        WordChartXml.Edit(document, chart, space => {
            var native = space.GetFirstChild<C.Chart>()!;
            native.AddChild(Title("Cached title"), true);
            native.PlotArea!.Elements<C.ValueAxis>().Single().AddChild(new C.Title(new C.ChartText(new C.StringReference(
                new C.Formula { Text = "Sheet1!$Z$1" }))), true);
        });
        byte[] workbookBefore = Workbook(document, chart);
        string before = WordChartXml.Read(chart).OuterXml;
        Assert.Throws<System.NotSupportedException>(() => chart.Data(OfficeChartType.Line, Data()));
        Assert.Equal(before, WordChartXml.Read(chart).OuterXml);
        Assert.Equal(workbookBefore, Workbook(document, chart));
    }

    [Theory]
    [InlineData(OfficeChartType.Scatter, OfficeChartType.Line)]
    [InlineData(OfficeChartType.Line, OfficeChartType.Scatter)]
    public void SharedUpdate_RejectsNumericFamilyOverridesBeforeAddingDrawing(OfficeChartType defaultKind, OfficeChartType renderKind) {
        using WordDocument document = WordDocument.Create();
        var data = new OfficeChartData(new[] { "A", "B" }, new[] { new OfficeSeries("Status", new[] { 1d, 2d }) {
            XValues = new[] { 1d, 2d },
            ShowMarkers = true,
            ChartType = renderKind
        } });
        Assert.Throws<System.NotSupportedException>(() => document.AddChart(defaultKind,data));
        Assert.Empty(document.Charts);
    }

    [Fact]
    public void SharedUpdate_RebuildsScatterWhenAnUnsupportedNativeLayerIsPresent() {
        using WordDocument document = WordDocument.Create();
        var chart = document.AddChart(OfficeChartType.Scatter,Data());
        var pie = document.AddChart(OfficeChartType.Pie,Data());
        var sourcePie = WordChartXml.Read(pie).Descendants<C.PieChart>().Single();
        WordChartXml.Edit(document, chart, space => {
            var edited = space.GetFirstChild<C.Chart>()!.PlotArea!;
            var extra = new C.Pie3DChart(sourcePie.Elements<C.PieChartSeries>().Single().CloneNode(true));
            edited.InsertBefore(extra, edited.Elements<C.ValueAxis>().First());
        });
        Assert.Empty(document.ValidateDocument());
        chart.Data(OfficeChartType.Scatter, Data());
        var plot = WordChartXml.Read(chart).GetFirstChild<C.Chart>()!.PlotArea!;
        Assert.Single(plot.Elements<C.ScatterChart>());
        Assert.Empty(plot.Elements<C.Pie3DChart>());
        Assert.Empty(document.ValidateDocument());
    }

    [Fact]
    public void SharedUpdate_MaterializesCachedWorkbookLinkedChartAndAxisTitles() {
        using WordDocument document = WordDocument.Create();
        var chart = document.AddChart(OfficeChartType.Line,Data());
        WordChartXml.Edit(document, chart, space => {
            var edited = space.GetFirstChild<C.Chart>()!;
            edited.AddChild(Title("Original title"), true);
            edited.PlotArea!.Elements<C.ValueAxis>().Single().AddChild(Title("Original axis"), true);
        });
        Assert.Empty(document.ValidateDocument());
        chart.Data(OfficeChartType.Line, Data());
        var native = WordChartXml.Read(chart).GetFirstChild<C.Chart>()!;
        Assert.Equal("Original title", native.Title!.InnerText);
        Assert.Equal("Original axis", native.PlotArea!.Elements<C.ValueAxis>().Single().GetFirstChild<C.Title>()!.InnerText);
        Assert.All(native.Descendants<C.Title>(), title => Assert.Empty(title.Descendants<C.StringReference>()));
        Assert.Empty(document.ValidateDocument());
        using var bytes = new MemoryStream();
        document.Save(bytes); bytes.Position = 0;
        using WordDocument reopened = WordDocument.Load(bytes);
        Assert.Equal("Original title", reopened.Charts.First().Title);
        Assert.Empty(reopened.ValidateDocument());
    }

    private static C.Title Title(string text) => new C.Title(new C.ChartText(new C.StringReference(
        new C.Formula { Text = "Sheet1!$Z$1" }, new C.StringCache(new C.PointCount { Val = 1 },
            new C.StringPoint { Index = 0, NumericValue = new C.NumericValue { Text = text } }))));

    private static OfficeChartData Data() => new OfficeChartData(new[] { "A", "B" },
        new[] { new OfficeSeries("Status", new[] { 1d, 2d }) { XValues = new[] { 1d, 2d } } });

    private static byte[] Workbook(WordDocument document, WordChart chart) =>
        WordChartXml.Part(document, chart).Parts(OfficeOpcRelationshipTypes.Package).Single().ReadBytes();
}
