using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Drawing.Charts;
using OfficeIMO.Word;
using Xunit;
using OfficeIMO.TestSupport.OpenXml;

namespace OfficeIMO.Tests;

public sealed class WordChartLiteralSliceTests {
    [Fact]
    public void AGroupAddedToAnAreaChartStaysBeforeTheSharedAxes() {
        using WordDocument document = WordDocument.Create();
        WordChart chart = document.AddEmptyChart();
        chart.AddCategories(new System.Collections.Generic.List<string> { "a", "b" });
        chart.AddArea("Area", new System.Collections.Generic.List<int> { 1, 2 }, OfficeColor.Red);
        chart.AddBar("Bar", new System.Collections.Generic.List<int> { 3, 4 }, OfficeColor.Blue);
        chart.AddLine("Line", new System.Collections.Generic.List<int> { 5, 6 }, OfficeColor.Green);

        using var output = new MemoryStream();
        document.Save(output);
        output.Position = 0;
        using var package = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(output, false);
        Assert.Empty(new DocumentFormat.OpenXml.Validation.OpenXmlValidator(FileFormatVersions.Microsoft365).Validate(package));
        PlotArea plotArea = package.MainDocumentPart!.ChartParts.Single().ChartSpace!.Descendants<PlotArea>().Single();
        Assert.Single(plotArea.Elements<CategoryAxis>());
        Assert.Single(plotArea.Elements<ValueAxis>());
        uint categoryAxis = plotArea.GetFirstChild<CategoryAxis>()!.AxisId!.Val!.Value;
        Assert.All(new DocumentFormat.OpenXml.OpenXmlCompositeElement[] { plotArea.GetFirstChild<AreaChart>()!, plotArea.GetFirstChild<BarChart>()!, plotArea.GetFirstChild<LineChart>()! },
            group => Assert.Equal(categoryAxis, group.Elements<AxisId>().First().Val!.Value));
    }

    [Theory]
    [InlineData(0)]
    [InlineData(1)]
    [InlineData(2)]
    public void RepeatedSliceAppendsKeepAlignedNativeCaches(int family) {
        using WordDocument document = WordDocument.Create();
        WordChart chart = document.AddEmptyChart();
        for (int index = 0; index < 256; index++)
            Append(chart, family, index.ToString(), index + 1);

        PieChartSeries series = WordChartXml.Read(chart).Descendants<PieChartSeries>().Single();
        StringLiteral categories = series.GetFirstChild<CategoryAxisData>()!.GetFirstChild<StringLiteral>()!;
        NumberLiteral values = series.GetFirstChild<Values>()!.GetFirstChild<NumberLiteral>()!;
        Assert.Equal(256U, categories.GetFirstChild<PointCount>()!.Val!.Value);
        Assert.Equal(256U, values.GetFirstChild<PointCount>()!.Val!.Value);
        Assert.Equal(255U, categories.Elements<StringPoint>().Last().Index!.Value);
        Assert.Equal(255U, values.Elements<NumericPoint>().Last().Index!.Value);
        Assert.Empty(document.ValidateDocument());
    }

    [Theory]
    [InlineData(0)]
    [InlineData(1)]
    [InlineData(2)]
    public void SliceAppend_CreatesMissingDataSourcesBeforeSeriesExtensions(int family) {
        using WordDocument document = WordDocument.Create();
        WordChart chart = document.AddEmptyChart();
        Append(chart, family, "A", 8);
        WordChartXml.Edit(document, chart, space => {
            PieChartSeries edited = space.Descendants<PieChartSeries>().Single();
            edited.RemoveAllChildren<CategoryAxisData>();
            edited.RemoveAllChildren<Values>();
            edited.Append(new PieSerExtensionList());
        });
        Assert.Empty(document.ValidateDocument());
        using var stream = new MemoryStream();
        document.Save(stream);
        stream.Position = 0;
        using WordDocument reopened = WordDocument.Load(stream);
        chart = reopened.Charts.Single();
        Append(chart, family, "B", 2);
        PieChartSeries series = WordChartXml.Read(chart).Descendants<PieChartSeries>().Single();
        Assert.Equal("extLst", series.LastChild!.LocalName);
        Assert.Equal("B", series.GetFirstChild<CategoryAxisData>()!.InnerText);
        Assert.Equal("2", series.GetFirstChild<Values>()!.Descendants<NumericValue>().Single().Text);
        Assert.Empty(reopened.ValidateDocument());
    }

    [Theory]
    [InlineData(0)]
    [InlineData(1)]
    [InlineData(2)]
    public void SliceAppend_RejectsAdditionalPlotGroupsBeforeMutation(int family) {
        using WordDocument document = WordDocument.Create();
        WordChart chart = document.AddEmptyChart();
        Append(chart, family, "A", 8);
        WordChartXml.Edit(document, chart, space => {
            PlotArea plot = space.GetFirstChild<Chart>()!.PlotArea!;
            OpenXmlCompositeElement extra = family == 0 ? new DoughnutChart(new HoleSize { Val = (byte)50 }) : new PieChart();
            plot.Append(extra);
        });
        string before = WordChartXml.Read(chart).OuterXml;
        Assert.Throws<NotSupportedException>(() => Append(chart, family, "B", 2));
        Assert.Equal(before, WordChartXml.Read(chart).OuterXml);
    }

    [Theory]
    [InlineData(0, false)]
    [InlineData(1, false)]
    [InlineData(2, false)]
    [InlineData(0, true)]
    [InlineData(1, true)]
    [InlineData(2, true)]
    public void SliceAppend_PreservesSparsePositionsNumericCategoriesAndDisabledLabels(int family, bool numeric) {
        using WordDocument document = WordDocument.Create();
        WordChart chart = document.AddEmptyChart();
        Append(chart, family, "1", 8);
        Append(chart, family, "2", 2);
        Append(chart, family, "3", 1);
        // Declared trailing gaps are also logical positions and must survive the append.
        uint next = numeric ? 3U : 5U;
        WordChartXml.Edit(document, chart, space => {
            Chart editedChart = space.GetFirstChild<Chart>()!;
            var editedLayer = (OpenXmlCompositeElement)editedChart.PlotArea!.ChildElements.First(element =>
                element is PieChart || element is Pie3DChart || element is DoughnutChart);
            editedLayer.RemoveAllChildren<DataLabels>();
            PieChartSeries editedSeries = editedLayer.GetFirstChild<PieChartSeries>()!;
            StringLiteral labels = editedSeries.GetFirstChild<CategoryAxisData>()!.GetFirstChild<StringLiteral>()!;
            labels.Elements<StringPoint>().Single(point => point.Index!.Value == 1).Remove();
            if (numeric) {
                var numbers = new NumberLiteral(new FormatCode { Text = "General" }, new PointCount { Val = 3 });
                foreach (StringPoint point in labels.Elements<StringPoint>())
                    numbers.Append(new NumericPoint { Index = point.Index!.Value, NumericValue = new NumericValue { Text = point.NumericValue!.Text } });
                editedSeries.GetFirstChild<CategoryAxisData>()!.ReplaceChild(numbers, labels);
            }
            NumberLiteral editedValues = editedSeries.GetFirstChild<Values>()!.GetFirstChild<NumberLiteral>()!;
            editedValues.Elements<NumericPoint>().Single(point => point.Index!.Value == 1).Remove();
            OpenXmlCompositeElement editedCategories = numeric ? editedSeries.GetFirstChild<CategoryAxisData>()!.GetFirstChild<NumberLiteral>()! : labels;
            if (numeric) {
                editedCategories.RemoveAllChildren<PointCount>();
                editedValues.RemoveAllChildren<PointCount>();
            } else {
                editedCategories.GetFirstChild<PointCount>()!.Val = next;
                editedValues.GetFirstChild<PointCount>()!.Val = next;
            }
            editedCategories.Append(numeric ? (OpenXmlElement)new ExtensionList() : new StrDataExtensionList());
            editedValues.Append(new ExtensionList());
        });
        using var stream = new MemoryStream();
        document.Save(stream);
        stream.Position = 0;
        using WordDocument imported = WordDocument.Load(stream);
        chart = imported.Charts.Single();
        Append(chart, family, "6", 4);
        Chart native = WordChartXml.Read(chart).GetFirstChild<Chart>()!;
        var layer = (OpenXmlCompositeElement)native.PlotArea!.ChildElements.First(element =>
            element is PieChart || element is Pie3DChart || element is DoughnutChart);
        PieChartSeries series = layer.GetFirstChild<PieChartSeries>()!;
        OpenXmlCompositeElement categories = numeric ? series.GetFirstChild<CategoryAxisData>()!.GetFirstChild<NumberLiteral>()! :
            series.GetFirstChild<CategoryAxisData>()!.GetFirstChild<StringLiteral>()!;
        NumberLiteral values = series.GetFirstChild<Values>()!.GetFirstChild<NumberLiteral>()!;
        Assert.Equal(next + 1, categories.GetFirstChild<PointCount>()!.Val!.Value);
        Assert.Equal(next + 1, values.GetFirstChild<PointCount>()!.Val!.Value);
        uint[] categoryIndexes = numeric
            ? categories.Elements<NumericPoint>().Select(point => point.Index!.Value).ToArray()
            : categories.Elements<StringPoint>().Select(point => point.Index!.Value).ToArray();
        Assert.Equal(new uint[] { 0, 2, next }, categoryIndexes);
        Assert.Equal(new uint[] { 0, 2, next }, values.Elements<NumericPoint>().Select(point => point.Index!.Value));
        Assert.Equal("4", values.Elements<NumericPoint>().Last().NumericValue!.Text);
        Assert.Equal("extLst", categories.LastChild!.LocalName);
        Assert.Equal("extLst", values.LastChild!.LocalName);
        Assert.Null(layer.GetFirstChild<DataLabels>());
        Assert.Empty(imported.ValidateDocument());
    }

    [Theory]
    [InlineData(0)]
    [InlineData(1)]
    [InlineData(2)]
    public void SliceCreation_PreservesDefaultValueAndPercentLabels(int family) {
        using WordDocument document = WordDocument.Create();
        WordChart chart = document.AddEmptyChart();
        Append(chart, family, "A", 8);
        DataLabels labels = WordChartXml.Read(chart).Descendants<DataLabels>().Single();
        Assert.True(labels.GetFirstChild<ShowValue>()!.Val!.Value);
        Assert.True(labels.GetFirstChild<ShowPercent>()!.Val!.Value);
        Assert.Empty(document.ValidateDocument());
    }

    [Theory]
    [InlineData(0)]
    [InlineData(1)]
    [InlineData(2)]
    public void SliceAppend_AcceptsAValueOnlyGapAtAnExistingCategory(int family) {
        using WordDocument document = WordDocument.Create();
        WordChart chart = document.AddEmptyChart();
        Append(chart, family, "A", 8);
        Append(chart, family, "B", 2);
        WordChartXml.Edit(document, chart, space => space.Descendants<PieChartSeries>().Single()
            .GetFirstChild<Values>()!.GetFirstChild<NumberLiteral>()!
            .Elements<NumericPoint>().Single(point => point.Index!.Value == 1).Remove());

        using var stream = new MemoryStream();
        document.Save(stream);
        stream.Position = 0;
        using WordDocument reopened = WordDocument.Load(stream);
        chart = reopened.Charts.Single();
        Append(chart, family, "C", 3);

        PieChartSeries series = WordChartXml.Read(chart).Descendants<PieChartSeries>().Single();
        Assert.Equal(new uint[] { 0, 1, 2 }, series.GetFirstChild<CategoryAxisData>()!
            .Descendants<StringPoint>().Select(point => point.Index!.Value));
        Assert.Equal(new uint[] { 0, 2 }, series.GetFirstChild<Values>()!
            .Descendants<NumericPoint>().Select(point => point.Index!.Value));
        Assert.Empty(reopened.ValidateDocument());
    }

    [Theory]
    [InlineData(0)]
    [InlineData(1)]
    [InlineData(2)]
    public void SliceAppend_RejectsMisalignedPositionsBeforeMutatingNativeData(int family) {
        using WordDocument document = WordDocument.Create();
        WordChart chart = document.AddEmptyChart();
        Append(chart, family, "A", 8);
        Append(chart, family, "B", 2);
        WordChartXml.Edit(document, chart, space =>
            space.Descendants<PieChartSeries>().Single().GetFirstChild<Values>()!.Descendants<NumericPoint>().Last().Index = 3U);
        string before = WordChartXml.Read(chart).OuterXml;
        Assert.Throws<InvalidOperationException>(() => Append(chart, family, "C", 1));
        Assert.Equal(before, WordChartXml.Read(chart).OuterXml);
    }

    private static void Append(WordChart chart, int family, string category, int value) {
        if (family == 0) chart.AddPie(category, value);
        else if (family == 1) chart.AddPie3D(category, value);
        else chart.AddDoughnut(category, value);
    }
}
