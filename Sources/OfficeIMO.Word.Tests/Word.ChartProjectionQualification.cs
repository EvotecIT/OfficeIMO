using DocumentFormat.OpenXml;
using OfficeIMO.Drawing;
using OfficeIMO.Word;
using OfficeIMO.Word.OpenXml;
using Xunit;
using A = DocumentFormat.OpenXml.Drawing;
using C = DocumentFormat.OpenXml.Drawing.Charts;
using S = DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.TestSupport.OpenXml;
using OfficeIMO.Core.Internal.OpenXml;

namespace OfficeIMO.Tests;

public sealed class WordChartProjectionQualificationTests {
    [Fact]
    public void Snapshot_RejectsUnrepresentedChartTextColorTransform() {
        using var document = WordDocument.Create();
        var chart = document.AddChart(OfficeChartType.ColumnClustered,            new OfficeChartData(new[] { "A" }, new[] { new OfficeSeries("Values", new[] { 3d }) }));
        WordChartXml.Edit(document, chart, space =>
            space.AddChild(new C.TextProperties(new A.BodyProperties(), new A.ListStyle(),
                new A.Paragraph(new A.ParagraphProperties(new A.DefaultRunProperties(
                    new A.SolidFill(new A.RgbColorModelHex(new A.Gamma()) { Val = "112233" }))))), true));
        string before = WordChartXml.Read(chart).OuterXml;
        Assert.False(chart.TryGetOfficeSnapshot(out _));
        Assert.Equal(before, WordChartXml.Read(chart).OuterXml);
    }

    [Theory]
    [InlineData("0", false, true)]
    [InlineData("0\"\u5E74\"", false, false)]
    [InlineData("0", true, false)]
    public void Snapshot_RejectsTextSettingsOnlyWhenAnyTextUsesThem(string format, bool underlined, bool drawn) {
        using var document = WordDocument.Create();
        var chart = document.AddChart(OfficeChartType.ColumnClustered, new OfficeChartData(new[] { "A" }, new[] { new OfficeSeries("Values", new[] { 3d }) }));
        WordChartXml.Edit(document, chart, space => {
            C.NumberingFormat axis = space.Descendants<C.ValueAxis>().Single().NumberingFormat!;
            axis.FormatCode = format;
            axis.SourceLinked = false;
            var defaults = new A.DefaultRunProperties(new A.UnderlineFill(new A.SolidFill(new A.RgbColorModelHex { Val = "FF0000" })),
                new A.LatinFont { Typeface = "Arial" }, new A.EastAsianFont { Typeface = "Yu Gothic" });
            space.AddChild(new C.TextProperties(new A.BodyProperties(), new A.ListStyle(), new A.Paragraph(new A.ParagraphProperties(defaults))), true);
            if (underlined) {
                foreach (A.DefaultRunProperties own in space.Descendants<A.DefaultRunProperties>().Where(item => item != defaults)) own.Underline = A.TextUnderlineValues.Single;
            }
        });
        bool read = chart.TryGetOfficeSnapshot(null, null, out _, out string? reason, out _);
        Assert.True(drawn == read, reason);
    }

    [Fact]
    public void Snapshot_RejectsDifferentChartScriptTypeface() {
        using var document = WordDocument.Create();
        var chart = document.AddChart(OfficeChartType.ColumnClustered,            new OfficeChartData(new[] { "\u6771\u4EAC" }, new[] { new OfficeSeries("Values", new[] { 3d }) }));
        WordChartXml.Edit(document, chart, space =>
            space.AddChild(new C.TextProperties(new A.BodyProperties(), new A.ListStyle(),
                new A.Paragraph(new A.ParagraphProperties(new A.DefaultRunProperties(
                    new A.LatinFont { Typeface = "Arial" }, new A.EastAsianFont { Typeface = "Yu Gothic" })))), true));
        Assert.False(chart.TryGetOfficeSnapshot(out _));
    }

    [Fact]
    public void Snapshot_RejectsEmptyNativeLabelSeparator() {
        using var document = WordDocument.Create();
        var chart = document.AddChart(OfficeChartType.Pie,            new OfficeChartData(new[] { "A" }, new[] { new OfficeSeries("Values", new[] { 3d }) }));
        WordChartXml.Edit(document, chart, space =>
            space.Descendants<C.DataLabels>().Single().AddChild(new C.Separator(string.Empty), true));
        Assert.False(chart.TryGetOfficeSnapshot(out _));
    }

    [Fact]
    public void Snapshot_RejectsUnresolvedFormulaBasedSeriesName() {
        using var document = WordDocument.Create();
        var chart = document.AddChart(OfficeChartType.ColumnClustered,            new OfficeChartData(new[] { "A" }, new[] { new OfficeSeries("Values", new[] { 3d }) }));
        WordChartXml.Edit(document, chart, space => {
            var text = space.Descendants<C.BarChartSeries>().Single().GetFirstChild<C.SeriesText>()!;
            text.GetFirstChild<C.StringReference>()!.StringCache!.Remove();
        });
        Assert.False(chart.TryGetOfficeSnapshot(out _));
    }

    [Fact]
    public void Snapshot_TreatsOmittedBarGroupingAsClusteredForOverlap() {
        using var document = WordDocument.Create();
        var chart = document.AddChart(OfficeChartType.ColumnClustered,            new OfficeChartData(new[] { "A" }, new[] { new OfficeSeries("Values", new[] { 3d }) }));
        WordChartXml.Edit(document, chart, space => {
            var bars = space.Descendants<C.BarChart>().Single();
            bars.GetFirstChild<C.BarGrouping>()!.Remove();
            bars.AddChild(new C.Overlap { Val = 0 }, true);
        });
        Assert.True(chart.TryGetOfficeSnapshot(out var snapshot));
        Assert.Equal(OfficeChartType.ColumnClustered, snapshot.ChartType);
    }

    [Fact]
    public void Snapshot_BoundsBubbleOverridesSeparatelyFromCachedPoints() {
        using var document = WordDocument.Create();
        var chart = document.AddChart(OfficeChartType.Bubble,            new OfficeChartData(new[] { "1" }, new[] { OfficeSeries.CreateBubble("Values", new[] { 1d }, new[] { 3d }, new[] { 5d }) }));
        WordChartXml.Edit(document, chart, space => {
            var series = space.Descendants<C.BubbleChartSeries>().Single();
            for (int index = 0; index < 10001; index++)
                series.InsertBefore(new C.DataPoint(new C.Index { Val = 99 }), series.GetFirstChild<C.XValues>());
        });
        Assert.True(chart.TryGetOfficeSnapshot(out _));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void Snapshot_RejectsFormulaLinkedTitleWithoutCachedText(bool axisTitle) {
        using var document = WordDocument.Create();
        var chart = document.AddChart(OfficeChartType.ColumnClustered, new OfficeChartData(new[] { "A" }, new[] { new OfficeSeries("Values", new[] { 3d }) }), new OfficeIMO.Word.WordChartOptions { Title = "Results" });
        if (axisTitle) chart.CategoryAxisTitle("Units");
        WordChartXml.Edit(document, chart, space => {
            C.Title title = axisTitle
                ? space.Descendants<C.CategoryAxis>().Single().GetFirstChild<C.Title>()!
                : space.GetFirstChild<C.Chart>()!.GetFirstChild<C.Title>()!;
            title.RemoveAllChildren<C.ChartText>();
            title.AddChild(new C.ChartText(new C.StringReference(new C.Formula("Sheet1!$A$1"))), true);
        });
        Assert.False(chart.TryGetOfficeSnapshot(out _));
    }

    [Fact]
    public void Snapshot_RejectsSeparateStackedLayersSharingAnAxisPair() {
        using var document = WordDocument.Create();
        var chart = document.AddChart(OfficeChartType.ColumnStacked,            new OfficeChartData(new[] { "A", "B" }, new[] { new OfficeSeries("First", new[] { 2d, 3d }) }));
        WordChartXml.Edit(document, chart, space => {
            C.PlotArea plot = space.GetFirstChild<C.Chart>()!.PlotArea!;
            C.BarChart second = (C.BarChart)plot.GetFirstChild<C.BarChart>()!.CloneNode(true);
            C.BarChartSeries series = second.Elements<C.BarChartSeries>().Single();
            series.GetFirstChild<C.Index>()!.Val = 1U;
            series.GetFirstChild<C.Order>()!.Val = 1U;
            plot.InsertAfter(second, plot.GetFirstChild<C.BarChart>());
        });
        Assert.Equal(2, WordChartXml.Read(chart).GetFirstChild<C.Chart>()!.PlotArea!.Elements<C.BarChart>().Count());
        Assert.False(chart.TryGetOfficeSnapshot(out _));
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    [InlineData(null)]
    public void Snapshot_LeavesOutHiddenWorkbookRowsUnlessTheChartShowsHiddenCells(bool? visibleOnly) {
        using var document = WordDocument.Create();
        var chart = AddChartWithTwoSeries(document);
        WordChartXml.Edit(document, chart, space => {
            C.Chart native = space.GetFirstChild<C.Chart>()!;
            // Office plots visible cells only when c:plotVisOnly is absent.
            if (visibleOnly.HasValue) native.GetFirstChild<C.PlotVisibleOnly>()!.Val = visibleOnly.Value;
            else native.GetFirstChild<C.PlotVisibleOnly>()!.Remove();
            // The last point of the second series is red and has no label.
            C.BarChartSeries second = native.Descendants<C.BarChartSeries>().Last();
            second.RemoveAllChildren<C.DataLabels>();
            second.AddChild(new C.DataPoint(new C.Index { Val = 2U }, new C.ChartShapeProperties(new A.SolidFill(new A.RgbColorModelHex { Val = "FF0000" }))), true);
            second.AddChild(new C.DataLabels(new C.DataLabel(new C.Index { Val = 2U }, new C.Delete { Val = true }), new C.ShowValue { Val = true }), true);
        });
        EditEmbeddedWorksheet(document, chart, worksheet => Row(worksheet, 3).Hidden = true);

        Assert.True(chart.TryGetOfficeSnapshot(out var snapshot));

        bool leftOut = visibleOnly != false;
        Assert.Equal(leftOut ? new[] { "A", "C" } : new[] { "A", "B", "C" }, snapshot.Data.Categories);
        Assert.Equal(leftOut ? new[] { 3d, 5d } : new[] { 3d, 4d, 5d }, snapshot.Data.Series[0].Values);
        Assert.Equal(leftOut ? new[] { 6d, 8d } : new[] { 6d, 7d, 8d }, snapshot.Data.Series[1].Values);
        Assert.Equal(OfficeColor.FromRgb(255, 0, 0), snapshot.Data.Series[1].PointColors![leftOut ? 1 : 2]);
        Assert.Equal(new[] { leftOut ? 1 : 2 }, snapshot.Layout!.HiddenDataLabelPointIndexes![1]);
    }

    [Fact]
    public void Snapshot_LeavesOutSeriesWhoseWorkbookColumnIsHidden() {
        using var document = WordDocument.Create();
        var chart = AddChartWithTwoSeries(document);
        WordChartXml.Edit(document, chart, space => {
            C.BarChartSeries[] native = space.Descendants<C.BarChartSeries>().ToArray();
            foreach (C.BarChartSeries item in native) item.RemoveAllChildren<C.DataLabels>();
            native[0].AddChild(new C.DataLabels(new C.ShowSeriesName { Val = true }), true);
            native[1].AddChild(new C.DataLabels(new C.ShowValue { Val = true }), true);
        });
        EditEmbeddedWorksheet(document, chart, worksheet => {
            var columns = worksheet.GetFirstChild<S.Columns>() ?? worksheet.InsertBefore(new S.Columns(), worksheet.GetFirstChild<S.SheetData>());
            columns.Append(new S.Column { Min = 2U, Max = 2U, Hidden = true });
        });

        Assert.True(chart.TryGetOfficeSnapshot(out var snapshot));

        var series = Assert.Single(snapshot.Data.Series);
        Assert.Equal("Second", series.Name);
        Assert.Equal(new[] { 6d, 7d, 8d }, series.Values);
        Assert.True(snapshot.Layout!.ShowDataLabelValues);
        Assert.False(snapshot.Layout.ShowDataLabelSeriesNames);
    }

    [Fact]
    public void Snapshot_LeavesOutRowsWithoutRecordsWhenTheSheetHidesRowsByDefault() {
        using var document = WordDocument.Create();
        var chart = AddChartWithTwoSeries(document);
        EditEmbeddedWorksheet(document, chart, worksheet => {
            // With zeroHeight a row without a record is hidden; a row record keeps its row visible.
            var format = worksheet.GetFirstChild<S.SheetFormatProperties>();
            if (format == null) {
                format = new S.SheetFormatProperties { DefaultRowHeight = 15D };
                worksheet.InsertBefore(format, worksheet.GetFirstChild<S.SheetData>());
            }
            format.ZeroHeight = true;
            Row(worksheet, 3).Remove();
        });

        Assert.True(chart.TryGetOfficeSnapshot(out var snapshot));

        Assert.Equal(new[] { "A", "C" }, snapshot.Data.Categories);
        Assert.Equal(new[] { 3d, 5d }, snapshot.Data.Series[0].Values);
    }

    [Fact]
    public void Snapshot_LeavesCategoryLabelsEmptyWhenTheirColumnIsHidden() {
        using var document = WordDocument.Create();
        var chart = AddChartWithTwoSeries(document);
        // Excel draws the visible values under empty labels, not numbered categories.
        EditEmbeddedWorksheet(document, chart, worksheet => {
            var columns = worksheet.GetFirstChild<S.Columns>() ?? worksheet.InsertBefore(new S.Columns(), worksheet.GetFirstChild<S.SheetData>());
            columns.Append(new S.Column { Min = 1U, Max = 1U, Hidden = true });
        });

        Assert.True(chart.TryGetOfficeSnapshot(out var snapshot));

        Assert.Equal(new[] { "", "", "" }, snapshot.Data.Categories);
        Assert.Equal(new[] { 3d, 4d, 5d }, snapshot.Data.Series[0].Values);
    }

    [Fact]
    public void Snapshot_IgnoresAHiddenSeriesWhenZeroBlanksCompareSeriesLengths() {
        using var document = WordDocument.Create();
        var chart = AddChartWithTwoSeries(document);
        WordChartXml.Edit(document, chart, space => {
            C.Chart native = space.GetFirstChild<C.Chart>()!;
            native.GetFirstChild<C.DisplayBlanksAs>()!.Val = C.DisplayBlanksAsValues.Zero;
        });
        EditEmbeddedWorksheet(document, chart, worksheet => {
            var columns = worksheet.GetFirstChild<S.Columns>() ?? worksheet.InsertBefore(new S.Columns(), worksheet.GetFirstChild<S.SheetData>());
            columns.Append(new S.Column { Min = 2U, Max = 2U, Hidden = true });
        });

        Assert.True(chart.TryGetOfficeSnapshot(out var snapshot));

        Assert.Equal(new[] { 6d, 7d, 8d }, Assert.Single(snapshot.Data.Series).Values);
    }

    // The column loses its hidden second value, and shares its axis with a line that keeps all three.
    [Fact]
    public void Snapshot_KeepsTheAxisOfAllGroupsWhenOneLosesAHiddenValue() {
        using var document = WordDocument.Create();
        var chart = AddChartWithTwoSeries(document);
        WordChartXml.Edit(document, chart, space => {
            C.PlotArea plot = space.Descendants<C.PlotArea>().Single();
            C.BarChart bars = plot.GetFirstChild<C.BarChart>()!;
            C.BarChartSeries[] both = bars.Elements<C.BarChartSeries>().ToArray();
            C.Formula hidden = both[0].GetFirstChild<C.Values>()!.Descendants<C.Formula>().Single();
            hidden.Text = hidden.Text.Replace("$2:", "$12:").Replace("$4", "$14");
            both[1].Remove();
            var line = new C.LineChart(new C.Grouping { Val = C.GroupingValues.Standard }, new C.VaryColors { Val = false },
                new C.LineChartSeries(both[1].ChildElements.Where(item => item is C.Index or C.Order or C.SeriesText or C.CategoryAxisData or C.Values).Select(item => item.CloneNode(true))));
            foreach (C.AxisId id in bars.Elements<C.AxisId>()) line.Append(id.CloneNode(true));
            plot.InsertAfter(line, bars);
        });
        EditEmbeddedWorksheet(document, chart, worksheet =>
            worksheet.GetFirstChild<S.SheetData>()!.Append(new S.Row { RowIndex = 13U, Hidden = true }));

        Assert.True(chart.TryGetOfficeSnapshot(out OfficeChartSnapshot? snapshot));
        Assert.Equal(3, snapshot!.Data.Categories.Count);
        Assert.Equal(new[] { false, false, true }, snapshot.Data.Series[0].Values.Select(double.IsNaN));
        Assert.DoesNotContain(snapshot.Data.Series[1].Values, double.IsNaN);
    }

    [Fact]
    public void Snapshot_LeavesOutTheNamesPastTheLastValue() {
        using var document = WordDocument.Create();
        var chart = AddChartWithTwoSeries(document);
        WordChartXml.Edit(document, chart, space => {
            C.Chart native = space.GetFirstChild<C.Chart>()!;
            native.GetFirstChild<C.DisplayBlanksAs>()!.Val = C.DisplayBlanksAsValues.Zero;
            // The categories read rows that stay visible, so they keep three labels while the remaining series has two.
            foreach (C.Formula categories in native.Descendants<C.CategoryAxisData>().SelectMany(data => data.Descendants<C.Formula>()))
                categories.Text = categories.Text.Replace("$2:", "$6:").Replace("$4", "$8");
        });
        EditEmbeddedWorksheet(document, chart, worksheet => {
            var columns = worksheet.GetFirstChild<S.Columns>() ?? worksheet.InsertBefore(new S.Columns(), worksheet.GetFirstChild<S.SheetData>());
            columns.Append(new S.Column { Min = 2U, Max = 2U, Hidden = true });
            Row(worksheet, 3).Hidden = true;
        });

        // The axis is as long as the longest list of values, so there is no missing third point to draw as zero.
        Assert.True(chart.TryGetOfficeSnapshot(out OfficeChartSnapshot? snapshot));
        Assert.Equal(2, snapshot!.Data.Categories.Count);
        Assert.Equal(2, Assert.Single(snapshot.Data.Series).Values.Count);
    }

    [Fact]
    public void SourceVisibility_IgnoresTheCategoriesOfAHiddenSeriesWhenZeroBlanksCompareLengths() {
        using var document = WordDocument.Create();
        var chart = AddChartWithTwoSeries(document);
        C.Chart native = WordChartXml.Read(chart).GetFirstChild<C.Chart>()!;
        native.GetFirstChild<C.DisplayBlanksAs>()!.Val = C.DisplayBlanksAsValues.Zero;
        // The first series, whose values are hidden, labels a fourth category the remaining series never reaches.
        C.CategoryAxisData first = native.Descendants<C.BarChartSeries>().First().GetFirstChild<C.CategoryAxisData>()!;
        C.Formula formula = first.Descendants<C.Formula>().Single();
        formula.Text = formula.Text.Replace("$4", "$5");
        C.StringCache cache = first.Descendants<C.StringCache>().Single();
        cache.GetFirstChild<C.PointCount>()!.Val = 4U;
        cache.Append(new C.StringPoint(new C.NumericValue("D")) { Index = 3U });
        EditEmbeddedWorksheet(document, chart, worksheet => {
            var columns = worksheet.GetFirstChild<S.Columns>() ?? worksheet.InsertBefore(new S.Columns(), worksheet.GetFirstChild<S.SheetData>());
            columns.Append(new S.Column { Min = 2U, Max = 2U, Hidden = true });
        });

        // The hidden-cell projection accepts it: nothing it keeps needs padding. (The flat Word projection still
        // declines series whose category caches differ, which is a separate rule.)
        Assert.True(OfficeIMO.OpenXml.Internal.OfficeOpenXmlChartSeriesReader.TryReadSourceVisibility(
            OwnedChartPart(document, chart), WordNodeXml.Node(native), out _, out string? reason), reason);
    }

    [Fact]
    public void LegacySnapshot_RejectsASeriesShortenedByHiddenCells() {
        using var document = WordDocument.Create();
        var chart = AddChartWithTwoSeries(document);
        WordChartXml.Edit(document, chart, space => {
            // The second series reads rows below the hidden one, so only the first loses a point.
            C.Formula second = space.Descendants<C.Values>().ElementAt(1).Descendants<C.Formula>().Single();
            second.Text = second.Text.Replace("$2:", "$6:").Replace("$4", "$8");
        });
        EditEmbeddedWorksheet(document, chart, worksheet => Row(worksheet, 3).Hidden = true);

        Assert.True(chart.TryGetOfficeSnapshot(out var shared));
        Assert.True(double.IsNaN(shared.Data.Series[0].Values[2]));
        // The legacy projection has no missing values, so it must not show the gap as zero.
        Assert.False(chart.TryGetSnapshot(out _));
    }

    [Fact]
    public void Snapshot_RejectsHiddenWorkbookCellsItCannotMatchToCachedPoints() {
        using var document = WordDocument.Create();
        var chart = AddChartWithTwoSeries(document);
        WordChartXml.Edit(document, chart, space => {
            // The cache covers fewer points than the hidden range has cells.
            var cache = space.Descendants<C.Values>().First().Descendants<C.NumberingCache>().Single();
            cache.GetFirstChild<C.PointCount>()!.Val = 2U;
            cache.Elements<C.NumericPoint>().Last().Remove();
        });
        EditEmbeddedWorksheet(document, chart, worksheet => Row(worksheet, 3).Hidden = true);

        Assert.False(chart.TryGetOfficeSnapshot(out _));
    }

    [Fact]
    public void Snapshot_KeepsCustomErrorAmountsWithTheVisiblePointsTheyBelongTo() {
        using var document = WordDocument.Create();
        var chart = AddChartWithTwoSeries(document);
        WordChartXml.Edit(document, chart, space => {
            C.BarChartSeries series = space.Descendants<C.BarChartSeries>().First();
            string sheet = series.GetFirstChild<C.Values>()!.Descendants<C.Formula>().Single().Text!.Split('!')[0];
            series.InsertBefore(new C.ErrorBars(new C.ErrorBarType { Val = C.ErrorBarValues.Plus },
                    new C.ErrorBarValueType { Val = C.ErrorValues.Custom }, new C.NoEndCap { Val = false },
                    new C.Plus(new C.NumberReference(new C.Formula(sheet + "!$D$2:$D$4"), new C.NumberingCache(new C.FormatCode("General"),
                        new C.PointCount { Val = 3U },
                        new C.NumericPoint(new C.NumericValue("1")) { Index = 0U },
                        new C.NumericPoint(new C.NumericValue("2")) { Index = 1U },
                        new C.NumericPoint(new C.NumericValue("3")) { Index = 2U })))),
                series.GetFirstChild<C.CategoryAxisData>());
        });
        EditEmbeddedWorksheet(document, chart, worksheet => Row(worksheet, 3).Hidden = true);

        Assert.True(chart.TryGetOfficeSnapshot(out var snapshot));

        Assert.Equal(new[] { 3d, 5d }, snapshot.Data.Series[0].Values);
        Assert.Equal(new[] { 1d, 3d }, Assert.Single(snapshot.Data.Series[0].ErrorBars!).PlusValues);
    }

    private static WordChart AddChartWithTwoSeries(WordDocument document) =>
        document.AddChart(OfficeChartType.ColumnClustered, new OfficeChartData(new[] { "A", "B", "C" }, new[] {
            new OfficeSeries("Values", new[] { 3d, 4d, 5d }), new OfficeSeries("Second", new[] { 6d, 7d, 8d }) }));

    private static S.Row Row(S.Worksheet worksheet, uint index) =>
        worksheet.Descendants<S.Row>().Single(row => row.RowIndex?.Value == index);

    private static void EditEmbeddedWorksheet(WordDocument document, WordChart chart, Action<S.Worksheet> edit) {
        WordPartView embedded = WordChartXml.Part(document, chart).Parts(OfficeOpcRelationshipTypes.Package).Single();
        using var bytes = new MemoryStream();
        byte[] content = embedded.ReadBytes();
        bytes.Write(content, 0, content.Length);
        bytes.Position = 0;
        using (var workbook = DocumentFormat.OpenXml.Packaging.SpreadsheetDocument.Open(bytes, true)) {
            S.Worksheet worksheet = workbook.WorkbookPart!.WorksheetParts.Single().Worksheet!;
            edit(worksheet);
            worksheet.Save();
        }
        WordPackageXml.Replace(embedded, bytes.ToArray());
    }

    /// <summary>The chart's part as the shared chart reader takes it.</summary>
    private static OfficeIMO.OpenXml.Internal.IOfficeChartPart OwnedChartPart(WordDocument document, WordChart chart) {
        string id = WordNodeXml.Read<DocumentFormat.OpenXml.Wordprocessing.Drawing>(chart.DrawingElement)
            .Descendants<C.ChartReference>().Single().Id!.Value!;
        return WordOwnedChartPart.Resolve(document, chart.DrawingElement, id) ?? throw new InvalidOperationException("The chart has no part.");
    }

    [Fact]
    public void Snapshot_IgnoresHiddenRowsAndColumnsOutsideReferencedChartRanges() {
        using var document = WordDocument.Create();
        var chart = document.AddChart(OfficeChartType.ColumnClustered,            new OfficeChartData(new[] { "A", "B" }, new[] { new OfficeSeries("Values", new[] { 3d, 4d }) }));
        WordChartXml.Edit(document, chart, space => space.GetFirstChild<C.Chart>()!.GetFirstChild<C.PlotVisibleOnly>()!.Val = true);
        EditEmbeddedWorksheet(document, chart, worksheet => {
            worksheet.GetFirstChild<S.SheetData>()!.Append(new S.Row { RowIndex = 1000U, Hidden = true });
            var columns = worksheet.GetFirstChild<S.Columns>() ?? new S.Columns();
            columns.Append(new S.Column { Min = 20U, Max = 20U, Hidden = true });
            if (columns.Parent == null) worksheet.AddChild(columns, true);
        });
        Assert.True(chart.TryGetOfficeSnapshot(out _));
    }

    [Fact]
    public void Snapshot_IgnoresTheListStyleOfADataTable() {
        using var document = WordDocument.Create();
        var chart = document.AddChart(OfficeChartType.Line, new OfficeChartData(new[] { "A", "B" }, new[] { new OfficeSeries("Values", new[] { 3d, 4d }) }));
        WordChartXml.Edit(document, chart, space => space.GetFirstChild<C.Chart>()!.PlotArea!.AddChild(new C.DataTable(new C.ShowHorizontalBorder { Val = true },
            new C.TextProperties(new A.BodyProperties(), new A.ListStyle(new A.Level1ParagraphProperties { Alignment = A.TextAlignmentTypeValues.Left }),
                new A.Paragraph(new A.ParagraphProperties(new A.DefaultRunProperties(new A.LatinFont { Typeface = "+mn-lt" }))))), true));

        Assert.True(chart.TryGetOfficeSnapshot(out var snapshot));
        // The theme font of the paragraph still applies.
        Assert.False(string.IsNullOrEmpty(snapshot!.Layout!.PlotDetails!.DataTable!.FontFamily));
    }

    // The hidden secondary axis comes first in the file and is not automatic, so it only agrees with days in a row,
    // whatever the order of the cached points.
    [Theory]
    [InlineData("45292", "45293", true)]
    [InlineData("45292", "45301", false)]
    public void Snapshot_TakesDatesFromThePrimaryAxisWhenTheOtherAxisAgrees(string first, string second, bool supported) {
        using var document = WordDocument.Create();
        var chart = document.AddChart(OfficeChartType.Line, new OfficeChartData(new[] { "A", "B" }, new[] { new OfficeSeries("Values", new[] { 3d, 4d }) }));
        chart.UpdateData(new OfficeChartData(new[] { "A", "B" }, new[] {
            new OfficeSeries("Values", new[] { 3d, 4d }),
            new OfficeSeries("Secondary", new[] { 1d, 2d }) { ShowMarkers = true, ChartType = OfficeChartType.Line, AxisGroup = OfficeChartAxisGroup.Secondary } }));
        WordChartXml.Edit(document, chart, space => {
            var plot = space.GetFirstChild<C.Chart>()!.PlotArea!;
            foreach (var categories in plot.Descendants<C.CategoryAxisData>())
                categories.InnerXml = "<c:numRef xmlns:c=\"http://schemas.openxmlformats.org/drawingml/2006/chart\"><c:f>Sheet1!$A$2:$A$3</c:f><c:numCache><c:formatCode>m/d/yyyy</c:formatCode><c:ptCount val=\"2\"/>" +
                    $"<c:pt idx=\"1\"><c:v>{second}</c:v></c:pt><c:pt idx=\"0\"><c:v>{first}</c:v></c:pt></c:numCache></c:numRef>";
            foreach (var text in space.Descendants<C.TextProperties>().ToList()) text.Remove();
            var axes = plot.Elements<C.CategoryAxis>().ToList();
            var primary = axes.Single(axis => axis.AxisPosition!.Val!.Value == C.AxisPositionValues.Bottom);
            var secondary = axes.Single(axis => axis != primary);
            var dates = new C.DateAxis();
            foreach (var child in primary.ChildElements.Where(child => child is not (C.LabelAlignment or C.NoMultiLevelLabels))) dates.Append(child.CloneNode(true));
            plot.ReplaceChild(dates, primary);
            secondary.GetFirstChild<C.AutoLabeled>()!.Val = false;
            secondary.Remove();
            plot.InsertBefore(secondary, dates);
        });

        bool read = chart.TryGetOfficeSnapshot(null, null, out var snapshot, out string? reason, out _);
        Assert.True(read == supported, reason);
        if (supported) Assert.NotNull(snapshot!.Layout!.PlotDetails!.DateAxis);
    }

    [Theory]
    [InlineData("legendEntry")]
    [InlineData("rotation")]
    [InlineData("labelSkip")]
    [InlineData("unequal")]
    [InlineData("emptyValues")]
    [InlineData("unequalSeries")]
    [InlineData("differentCategories")]
    [InlineData("titleParagraphs")]
    [InlineData("titleBreak")]
    [InlineData("dataTableEffect")]
    [InlineData("dataTableRotation")]
    [InlineData("dataTableSuperscript")]
    [InlineData("radialHierarchy")]
    [InlineData("secondaryCategory")]
    [InlineData("labelOffset")]
    [InlineData("rounded")]
    [InlineData("labelAlignment")]
    [InlineData("barShape")]
    [InlineData("barSeriesShape")]
    [InlineData("userShapes")]
    [InlineData("radialNoVary")]
    public void Snapshot_RejectsUnrepresentedNativeChartContent(string feature) {
        using var document = WordDocument.Create();
        var kind = feature.StartsWith("radial", StringComparison.Ordinal) ? OfficeChartType.Pie :
            feature.StartsWith("bar", StringComparison.Ordinal) ? OfficeChartType.ColumnClustered : OfficeChartType.Line;
        var chart = document.AddChart(kind, new OfficeChartData(new[] { "A", "B" }, new[] {
            new OfficeSeries("Values", new[] { 3d, 4d }) }), new OfficeIMO.Word.WordChartOptions { Title = "Revenue" });
        if (feature == "secondaryCategory") chart.UpdateData(new OfficeChartData(new[] { "A", "B" }, new[] {
            new OfficeSeries("Values", new[] { 3d, -4d }),
            new OfficeSeries("Secondary", new[] { 1d, 2d }) {
                ShowMarkers = true,
                ChartType = OfficeChartType.Line,
                AxisGroup = OfficeChartAxisGroup.Secondary
            } }));
        // The drawing part goes in first: adding a part works on the package, not on the chart markup.
        string? userShapesId = null;
        if (feature == "userShapes") {
            userShapesId = WordPackageXml.AddPart(document, WordChartXml.Part(document, chart).PartName,
                "http://schemas.openxmlformats.org/officeDocument/2006/relationships/chartUserShapes",
                "application/vnd.openxmlformats-officedocument.drawingml.chartshapes+xml", "/word/drawings/drawing1.xml",
                System.Text.Encoding.UTF8.GetBytes("<c:userShapes xmlns:c=\"http://schemas.openxmlformats.org/drawingml/2006/chart\"/>")).RelationshipId;
        }
        WordChartXml.Edit(document, chart, space => {
            var native = space.GetFirstChild<C.Chart>()!;
            var plot = native.PlotArea!;
            var layer = plot.ChildElements.OfType<OpenXmlCompositeElement>().First(item => item.LocalName.EndsWith("Chart", StringComparison.Ordinal));
            var series = layer.ChildElements.OfType<OpenXmlCompositeElement>().First(item => item.LocalName == "ser");
            if (feature == "legendEntry") native.GetFirstChild<C.Legend>()!.AddChild(new C.LegendEntry(new C.Index { Val = 0 }, new C.TextProperties(new A.BodyProperties(), new A.ListStyle(), new A.Paragraph(new A.ParagraphProperties(new A.DefaultRunProperties { FontSize = 2400 })))), true);
            else if (feature == "rotation") space.AddChild(new C.TextProperties(new A.BodyProperties { Rotation = 5400000 }, new A.ListStyle(), new A.Paragraph()), true);
            else if (feature == "labelSkip") plot.GetFirstChild<C.CategoryAxis>()!.AddChild(new C.TickLabelSkip { Val = 2 }, true);
            else if (feature == "unequal") { var cache = series.Descendants<C.Values>().Single(); cache.Descendants<C.NumericPoint>().Last().Remove(); cache.Descendants<C.PointCount>().Single().Val = 1; }
            else if (feature == "emptyValues") series.GetFirstChild<C.Values>()!.Remove();
            else if (feature == "unequalSeries" || feature == "differentCategories") {
                var sibling = (OpenXmlCompositeElement)series.CloneNode(true);
                sibling.GetFirstChild<C.Index>()!.Val = 1;
                sibling.GetFirstChild<C.Order>()!.Val = 1;
                if (feature == "unequalSeries") {
                    sibling.Descendants<C.NumericPoint>().Last().Remove();
                    sibling.Descendants<C.Values>().Single().Descendants<C.PointCount>().Single().Val = 1;
                } else sibling.GetFirstChild<C.CategoryAxisData>()!.Descendants<C.StringPoint>().Last().NumericValue!.Text = "Different category";
                layer.InsertAfter(sibling, series);
            }
            else if (feature == "titleParagraphs") native.GetFirstChild<C.Title>()!.Descendants<C.RichText>().Single().Append(new A.Paragraph(new A.Run(new A.Text("2026"))));
            else if (feature == "titleBreak") native.GetFirstChild<C.Title>()!.GetFirstChild<C.ChartText>()!.GetFirstChild<C.RichText>()!.Descendants<A.Paragraph>().Single().Append(new A.Break(), new A.Run(new A.Text("2026")));
            else if (feature == "dataTableEffect") plot.AddChild(new C.DataTable(new C.ShowHorizontalBorder { Val = true }, new C.ChartShapeProperties(new A.EffectList(new A.Glow(new A.RgbColorModelHex { Val = "FF0000" }) { Radius = 63500L }))), true);
            else if (feature == "dataTableRotation") plot.AddChild(new C.DataTable(new C.ShowHorizontalBorder { Val = true }, new C.TextProperties(new A.BodyProperties { Rotation = -5400000 }, new A.ListStyle(), new A.Paragraph())), true);
            else if (feature == "dataTableSuperscript") plot.AddChild(new C.DataTable(new C.ShowHorizontalBorder { Val = true }, new C.TextProperties(new A.BodyProperties(), new A.ListStyle(),
                new A.Paragraph(new A.ParagraphProperties(new A.DefaultRunProperties { Baseline = 30000 })))), true);
            else if (feature == "radialHierarchy") series.GetFirstChild<C.CategoryAxisData>()!.InnerXml = "<c:multiLvlStrRef xmlns:c=\"http://schemas.openxmlformats.org/drawingml/2006/chart\"><c:multiLvlStrCache><c:ptCount val=\"2\"/>" +
                "<c:lvl><c:pt idx=\"0\"><c:v>A</c:v></c:pt><c:pt idx=\"1\"><c:v>B</c:v></c:pt></c:lvl><c:lvl><c:pt idx=\"0\"><c:v>Both</c:v></c:pt></c:lvl></c:multiLvlStrCache></c:multiLvlStrRef>";
            else if (feature == "secondaryCategory") plot.Elements<C.CategoryAxis>().Single(axis => axis.AxisPosition!.Val!.Value == C.AxisPositionValues.Top).GetFirstChild<C.Delete>()!.Val = false;
            else if (feature == "labelOffset") plot.GetFirstChild<C.CategoryAxis>()!.GetFirstChild<C.LabelOffset>()!.Val = 200;
            else if (feature == "rounded") space.GetFirstChild<C.RoundedCorners>()!.Val = true;
            else if (feature == "labelAlignment") plot.GetFirstChild<C.CategoryAxis>()!.AddChild(new C.LabelAlignment { Val = C.LabelAlignmentValues.Left }, true);
            else if (feature == "barShape" || feature == "barSeriesShape") {
                var shape = new OpenXmlUnknownElement("c", "shape", "http://schemas.openxmlformats.org/drawingml/2006/chart");
                shape.SetAttribute(new OpenXmlAttribute("val", "", "cylinder"));
                (feature == "barShape" ? layer : series).Append(shape);
            }
            else if (feature == "userShapes") {
                var shapes = new OpenXmlUnknownElement("c", "userShapes", "http://schemas.openxmlformats.org/drawingml/2006/chart");
                shapes.SetAttribute(new OpenXmlAttribute("r", "id", "http://schemas.openxmlformats.org/officeDocument/2006/relationships", userShapesId!));
                space.Append(shapes);
            }
            else if (feature == "radialNoVary") layer.RemoveAllChildren<C.VaryColors>();
        });
        string before = WordChartXml.Read(chart).OuterXml;
        Assert.False(chart.TryGetOfficeSnapshot(out _));
        Assert.Equal(before, WordChartXml.Read(chart).OuterXml);
    }
}
