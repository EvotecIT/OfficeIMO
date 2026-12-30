using System.Collections;
using System.Reflection;
using System.Text;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Drawing.Charts;
using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using OfficeIMO.Word.Pdf;
using A = DocumentFormat.OpenXml.Drawing;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public class PdfDocumentChartDrawingTests {
    [Fact]
    public void FlowDrawing_RenderedChartHasSharedQualityReport() {
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.Line, new OfficeChartData(
                new[] { "Q1", "Q2", "Q3" },
                new[] {
                    new OfficeSeries("Actual", new[] { 12D, 18D, 24D })
                })) {
            Name = "Quality chart",
            Title = "Quality Report",
            Width = global::OfficeIMO.OfficeLength.Points(320D),
            Height = global::OfficeIMO.OfficeLength.Points(190D)
        });

        OfficeDrawingQualityReport quality = OfficeDrawingQualityAnalyzer.Analyze(drawing);
        Assert.Equal(320D, drawing.Width);
        Assert.Equal(190D, drawing.Height);
        Assert.False(quality.HasIssues, string.Join("; ", quality.Issues.Select(issue => issue.ToString())));
    }

    [Fact]
    public void FlowDrawing_ClampsSmallSnapshotExtentsBeforeLayout() {
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.Line, new OfficeChartData(
                new[] { "Q1", "Q2" },
                new[] {
                    new OfficeSeries("Actual", new[] { 1D, 2D })
                })) {
            Name = "Native extent chart",
            Title = "Native Extents",
            Width = global::OfficeIMO.OfficeLength.Points(180D),
            Height = global::OfficeIMO.OfficeLength.Points(118D)
        });

        Assert.Equal(240D, drawing.Width);
        Assert.Equal(150D, drawing.Height);
    }

    [Fact]
    public void FlowDrawing_Honors_Chart_Title_Top_Padding() {
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.Pie, new OfficeChartData(
                new[] { "Passed", "Failed" },
                new[] {
                    new OfficeSeries("Outcomes", new[] { 4D, 2D })
                })) {
            Name = "Title padding chart",
            Title = "Padded Title",
            Width = global::OfficeIMO.OfficeLength.Points(320D),
            Height = global::OfficeIMO.OfficeLength.Points(200D),
            Layout = new OfficeChartLayout() {
                ShowDataLabels = true,
                ShowDataLabelValues = true,
                TitleTopPadding = OfficeLength.Points(31D)
            }
        });

        OfficeDrawingText title = drawing.Elements.OfType<OfficeDrawingText>().Single(text => text.Text == "Padded Title");

        Assert.Equal(31D, title.Y);
    }

    [Fact]
    public void ScatterRange_IncludesSharedXValuesWhenSeriesMixExplicitAndSharedCoordinates() {
        var series = new[] {
            new OfficeSeries("Explicit", new[] { 4D, 5D }) { XValues = new[] { 10D, 20D } },
            new OfficeSeries("Shared", new[] { 1D, 2D })
        };
        MethodInfo method = typeof(OfficeChartDrawingRenderer).GetMethod("GetScatterXRange", BindingFlags.NonPublic | BindingFlags.Static)!;

        object range = method.Invoke(null, new object[] { series, new[] { 100D, 200D } })!;

        double min = (double)range.GetType().GetProperty("Min")!.GetValue(range)!;
        double max = (double)range.GetType().GetProperty("Max")!.GetValue(range)!;
        Assert.Equal(10D, min);
        Assert.Equal(200D, max);
    }

    [Fact]
    public void PercentStackedRange_PreservesNegativeStacksBelowZero() {
        var series = new[] {
            new OfficeSeries("Positive", new[] { 6D, 4D }),
            new OfficeSeries("Negative", new[] { -3D, 2D })
        };
        MethodInfo method = typeof(OfficeChartDrawingRenderer).GetMethod("GetPercentStackedSeriesRange", BindingFlags.NonPublic | BindingFlags.Static)!;

        object range = method.Invoke(null, new object[] { series, 2 })!;

        double min = (double)range.GetType().GetProperty("Min")!.GetValue(range)!;
        double max = (double)range.GetType().GetProperty("Max")!.GetValue(range)!;
        Assert.Equal(-1D, min);
        Assert.Equal(1D, max);
    }

    [Fact]
    public void WordChartCategoryExtraction_PadsShortCategoryCacheToValueCount() {
        var categoryAxisData = new CategoryAxisData(
            new StringReference(
                new StringCache(
                    new PointCount { Val = 1U },
                    new StringPoint(new NumericValue("Only")) { Index = 0U })));
        MethodInfo method = typeof(WordPdfConverterExtensions).GetMethod("ExtractNativeWordChartCategories", BindingFlags.NonPublic | BindingFlags.Static)!;

        var categories = (IReadOnlyList<string>)method.Invoke(null, new object?[] { Node(categoryAxisData), 3 })!;

        Assert.Equal(new[] { "Only", "Category 2", "Category 3" }, categories);
    }

    [Fact]
    public void WordChartCategoryExtraction_PreservesExplicitBlankCacheLabels() {
        var categoryAxisData = new CategoryAxisData(
            new StringReference(
                new StringCache(
                    new PointCount { Val = 3U },
                    new StringPoint(new NumericValue(string.Empty)) { Index = 1U },
                    new StringPoint(new NumericValue("Visible")) { Index = 2U })));
        MethodInfo method = typeof(WordPdfConverterExtensions).GetMethod("ExtractNativeWordChartCategories", BindingFlags.NonPublic | BindingFlags.Static)!;

        var categories = (IReadOnlyList<string>)method.Invoke(null, new object?[] { Node(categoryAxisData), 3 })!;

        Assert.Equal(new[] { "Category 1", string.Empty, "Visible" }, categories);
    }

    [Fact]
    public void WordChartNumberExtraction_RejectsSparsePointIndexesBeyondLimit() {
        var values = new Values(
            new NumberReference(
                new NumberingCache(
                    new PointCount { Val = 1U },
                    new NumericPoint(new NumericValue("1")) { Index = 2_000_000U })));
        MethodInfo method = typeof(WordPdfConverterExtensions).GetMethod("ExtractNativeWordChartNumberValues", BindingFlags.NonPublic | BindingFlags.Static)!;

        TargetInvocationException exception = Assert.Throws<TargetInvocationException>(() => method.Invoke(null, new object?[] { Node(values) }));

        Assert.Contains("point index", exception.InnerException?.Message);
    }

    [Fact]
    public void WordChartNumberExtraction_RejectsADeclaredCountBeyondLimit() {
        var values = new Values(new NumberReference(new NumberingCache(
            new PointCount { Val = 2_000_000U },
            new NumericPoint(new NumericValue("1")) { Index = 6_000U })));
        MethodInfo method = typeof(WordPdfConverterExtensions).GetMethod("ExtractNativeWordChartNumberValues", BindingFlags.NonPublic | BindingFlags.Static)!;

        TargetInvocationException exception = Assert.Throws<TargetInvocationException>(() => method.Invoke(null, new object?[] { Node(values) }));

        Assert.Contains("maximum supported point count", exception.InnerException?.Message);
    }

    [Fact]
    public void WordChartNumberExtraction_RejectsALongCacheWithFewStoredPoints() {
        var values = new Values(new NumberReference(new NumberingCache(new NumericPoint(new NumericValue("1")) { Index = 999_999U })));
        MethodInfo method = typeof(WordPdfConverterExtensions).GetMethod("ExtractNativeWordChartNumberValues", BindingFlags.NonPublic | BindingFlags.Static)!;

        Assert.Throws<TargetInvocationException>(() => method.Invoke(null, new object?[] { Node(values) }));
    }

    [Fact]
    public void WordChartSeriesExtraction_LimitsCategoriesTimesSeries() {
        var chartElement = new BarChart(new BarDirection { Val = BarDirectionValues.Column });
        for (uint index = 0; index < 5; index++) chartElement.Append(CreateBarSeries(index, new[] { "Q1" }, index == 0 ? new double[10_000] : new[] { 1D }));
        chartElement.Elements<BarChartSeries>().First().Descendants<NumericPoint>().Last().Index = 999_999U;
        var chart = new Chart(new PlotArea(chartElement));
        MethodInfo method = typeof(WordPdfConverterExtensions).GetMethod("ExtractNativeWordChartSeries", BindingFlags.NonPublic | BindingFlags.Static)!;

        TargetInvocationException exception = Assert.Throws<TargetInvocationException>(() => method.Invoke(null, new object?[] {
            Node(chart), Node(chartElement), OfficeChartType.ColumnClustered, new Dictionary<string, OfficeColor>(), NoNode, null }));

        Assert.Contains("maximum supported point count", exception.InnerException?.Message);
    }

    [Fact]
    public void WordChartLayout_RejectsOversizedDataLabelPointIndexes() {
        var chartElement = new BarChart(
            new BarDirection { Val = BarDirectionValues.Column },
            CreateBarSeries(0U, new[] { "Q1" }, new[] { 1D }, new DataLabels(
                new DataLabel(
                    new DocumentFormat.OpenXml.Drawing.Charts.Index { Val = 2_000_000U },
                    new ShowValue { Val = true }))));
        var plotArea = new PlotArea(chartElement);
        var chart = new Chart(plotArea);
        MethodInfo method = typeof(WordPdfConverterExtensions).GetMethod("CreateNativeWordChartLayout", BindingFlags.NonPublic | BindingFlags.Static)!;

        TargetInvocationException exception = Assert.Throws<TargetInvocationException>(() => method.Invoke(null, new object[] { Node(chart), Node(chartElement), Node(plotArea), OfficeChartType.ColumnClustered, 1, NoNode }));

        Assert.Contains("point index", exception.InnerException?.Message);
    }

    [Fact]
    public void WordChartSeriesExtraction_ExtendsCategoriesAcrossAllSeries() {
        var chart = new BarChart(
            new BarDirection { Val = BarDirectionValues.Column },
            new BarGrouping { Val = BarGroupingValues.Clustered },
            CreateBarSeries(0U, new[] { "Q1", "Q2" }, new[] { 1D, 2D }),
            CreateBarSeries(1U, new[] { "Q1", "Q2", "Q3", "Q4" }, new[] { 3D, 4D, 5D, 6D }));
        OfficeChartType kind = OfficeChartType.ColumnClustered;

        var series = ExtractNativeWordChartSeries(new Chart(), chart, kind, out IReadOnlyList<string> categories);

        Assert.Equal(2, series.Count);
        Assert.Equal(new[] { "Q1", "Q2", "Q3", "Q4" }, categories);
    }

    [Fact]
    public void WordChartSeriesExtraction_RejectsTooManySeriesBeforeOrdering() {
        var chart = new BarChart(
            new BarDirection { Val = BarDirectionValues.Column },
            new BarGrouping { Val = BarGroupingValues.Clustered });
        for (uint index = 0; index < 257; index++) {
            chart.Append(CreateBarSeries(index, new[] { "Q1" }, new[] { 1D }));
        }

        OfficeChartType kind = OfficeChartType.ColumnClustered;

        Exception exception = Assert.ThrowsAny<Exception>(() => ExtractNativeWordChartSeries(new Chart(), chart, kind));

        Assert.Contains("maximum supported series count", exception.Message);
    }

    [Fact]
    public void WordChartSeriesExtraction_PreservesNonPiePointFillColors() {
        OfficeColor highlight = OfficeColor.Parse("#F76707");
        BarChartSeries barSeries = CreateBarSeries(0U, new[] { "Q1", "Q2" }, new[] { 1D, 2D });
        barSeries.Append(new DataPoint(
            new DocumentFormat.OpenXml.Drawing.Charts.Index { Val = 1U },
            new ChartShapeProperties(new A.SolidFill(new A.RgbColorModelHex { Val = "F76707" }))));
        var chart = new BarChart(
            new BarDirection { Val = BarDirectionValues.Column },
            new BarGrouping { Val = BarGroupingValues.Clustered },
            barSeries);
        OfficeChartType kind = OfficeChartType.ColumnClustered;

        var series = ExtractNativeWordChartSeries(new Chart(), chart, kind);

        OfficeSeries extracted = Assert.Single(series);
        Assert.NotNull(extracted.PointColors);
        Assert.Null(extracted.PointColors![0]);
        Assert.Equal(highlight, extracted.PointColors[1]);
    }

    [Fact]
    public void WordChartSeriesExtraction_SeedsPointColorsForVaryColorsNonPieCharts() {
        var chart = new BarChart(
            new BarDirection { Val = BarDirectionValues.Column },
            new BarGrouping { Val = BarGroupingValues.Clustered },
            new VaryColors { Val = true },
            CreateBarSeries(0U, new[] { "Q1", "Q2", "Q3" }, new[] { 1D, 2D, 3D }));
        OfficeChartType kind = OfficeChartType.ColumnClustered;

        var series = ExtractNativeWordChartSeries(new Chart(), chart, kind);

        OfficeSeries extracted = Assert.Single(series);
        Assert.NotNull(extracted.PointColors);
        Assert.Equal(OfficeChartDrawingRenderer.GetSeriesColor(0), extracted.PointColors![0]);
        Assert.Equal(OfficeChartDrawingRenderer.GetSeriesColor(1), extracted.PointColors[1]);
        Assert.Equal(OfficeChartDrawingRenderer.GetSeriesColor(2), extracted.PointColors[2]);
    }

    [Fact]
    public void WordChartSeriesExtraction_PreservesPerSeriesMarkerVisibility() {
        var visible = CreateLineSeries(0U, new[] { "Q1", "Q2" }, new[] { 1D, 2D });
        var hidden = CreateLineSeries(1U, new[] { "Q1", "Q2" }, new[] { 3D, 4D });
        hidden.InsertBefore(new Marker(new Symbol { Val = MarkerStyleValues.None }), hidden.GetFirstChild<CategoryAxisData>());
        var chart = new LineChart(visible, hidden);
        OfficeChartType kind = OfficeChartType.Line;

        var series = ExtractNativeWordChartSeries(new Chart(), chart, kind);

        Assert.Equal(2, series.Count);
        Assert.True(series[0].ShowMarkers);
        Assert.False(series[1].ShowMarkers);
    }

    [Fact]
    public void WordChartLayout_PreservesLegendOnlyNonDefaultPosition() {
        var chartElement = new BarChart(new BarDirection { Val = BarDirectionValues.Column });
        var plotArea = new PlotArea(chartElement);
        var chart = new Chart(
            plotArea,
            new Legend(new LegendPosition { Val = LegendPositionValues.Top }));
        MethodInfo method = typeof(WordPdfConverterExtensions).GetMethod("CreateNativeWordChartLayout", BindingFlags.NonPublic | BindingFlags.Static)!;

        var layout = (OfficeChartLayout?)method.Invoke(null, new object[] { Node(chart), Node(chartElement), Node(plotArea), OfficeChartType.ColumnClustered, 2, NoNode })!;

        Assert.NotNull(layout);
        Assert.True(layout!.ShowLegend);
        Assert.Equal(OfficeChartLegendPosition.Top, layout.LegendPosition);
    }

    [Fact]
    public void WordChartLayout_UsesRenderableSeriesDataLabelsWhenChartLevelIsAbsent() {
        var chartElement = new BarChart(
            new BarDirection { Val = BarDirectionValues.Column },
            CreateBarSeries(0U, new[] { "Q1" }, new[] { 1D }, new DataLabels(new ShowValue { Val = true })));
        var plotArea = new PlotArea(chartElement);
        var chart = new Chart(plotArea);
        MethodInfo method = typeof(WordPdfConverterExtensions).GetMethod("CreateNativeWordChartLayout", BindingFlags.NonPublic | BindingFlags.Static)!;

        var layout = (OfficeChartLayout?)method.Invoke(null, new object[] { Node(chart), Node(chartElement), Node(plotArea), OfficeChartType.ColumnClustered, 1, NoNode })!;

        Assert.NotNull(layout);
        Assert.True(layout!.ShowDataLabels);
        Assert.True(layout.ShowDataLabelValues);
    }

    [Fact]
    public void WordChartLayout_ScopesSeriesLevelDataLabelsToOwningSeries() {
        var chartElement = new BarChart(
            new BarDirection { Val = BarDirectionValues.Column },
            CreateBarSeries(0U, new[] { "Q1" }, new[] { 1D }),
            CreateBarSeries(1U, new[] { "Q1" }, new[] { 2D }, new DataLabels(new ShowValue { Val = true })));
        var plotArea = new PlotArea(chartElement);
        var chart = new Chart(plotArea);
        MethodInfo method = typeof(WordPdfConverterExtensions).GetMethod("CreateNativeWordChartLayout", BindingFlags.NonPublic | BindingFlags.Static)!;

        var layout = (OfficeChartLayout?)method.Invoke(null, new object[] { Node(chart), Node(chartElement), Node(plotArea), OfficeChartType.ColumnClustered, 1, NoNode })!;

        Assert.NotNull(layout);
        Assert.True(layout!.ShowDataLabels);
        Assert.NotNull(layout.DataLabelSeriesIndexes);
        Assert.Equal(new[] { 1 }, layout.DataLabelSeriesIndexes);
    }

    [Fact]
    public void WordChartLayout_PreservesPointLevelDataLabelOverrides() {
        var chartElement = new BarChart(
            new BarDirection { Val = BarDirectionValues.Column },
            CreateBarSeries(0U, new[] { "Q1", "Q2" }, new[] { 1D, 2D }, new DataLabels(
                new DataLabel(
                    new DocumentFormat.OpenXml.Drawing.Charts.Index { Val = 1U },
                    new ShowValue { Val = true }),
                new DataLabel(
                    new DocumentFormat.OpenXml.Drawing.Charts.Index { Val = 0U },
                    new Delete { Val = true }))));
        var plotArea = new PlotArea(chartElement);
        var chart = new Chart(plotArea);
        MethodInfo method = typeof(WordPdfConverterExtensions).GetMethod("CreateNativeWordChartLayout", BindingFlags.NonPublic | BindingFlags.Static)!;

        var layout = (OfficeChartLayout?)method.Invoke(null, new object[] { Node(chart), Node(chartElement), Node(plotArea), OfficeChartType.ColumnClustered, 2, NoNode })!;

        Assert.NotNull(layout);
        Assert.True(layout!.ShowDataLabels);
        Assert.NotNull(layout.DataLabelPointIndexes);
        Assert.Equal(new[] { 1 }, layout.DataLabelPointIndexes![0]);
        Assert.NotNull(layout.HiddenDataLabelPointIndexes);
        Assert.Equal(new[] { 0 }, layout.HiddenDataLabelPointIndexes![0]);
    }

    [Fact]
    public void WordChartLayout_PreservesOverlayLegendFlag() {
        var chartElement = new BarChart(new BarDirection { Val = BarDirectionValues.Column });
        var plotArea = new PlotArea(chartElement);
        var chart = new Chart(
            plotArea,
            new Legend(
                new LegendPosition { Val = LegendPositionValues.Right },
                new Overlay { Val = true }));
        MethodInfo method = typeof(WordPdfConverterExtensions).GetMethod("CreateNativeWordChartLayout", BindingFlags.NonPublic | BindingFlags.Static)!;

        var layout = (OfficeChartLayout?)method.Invoke(null, new object[] { Node(chart), Node(chartElement), Node(plotArea), OfficeChartType.ColumnClustered, 2, NoNode })!;

        Assert.NotNull(layout);
        Assert.True(layout!.ShowLegend);
        Assert.True(layout.OverlayLegend);
    }

    [Fact]
    public void WordChartLayout_PreservesMarkerOnlyScatterAndLineRadarStyles() {
        MethodInfo method = typeof(WordPdfConverterExtensions).GetMethod("CreateNativeWordChartLayout", BindingFlags.NonPublic | BindingFlags.Static)!;

        var scatterElement = new ScatterChart(new ScatterStyle { Val = ScatterStyleValues.Marker });
        var scatterPlotArea = new PlotArea(scatterElement);
        var scatterChart = new Chart(scatterPlotArea);
        var scatterLayout = (OfficeChartLayout?)method.Invoke(null, new object[] { Node(scatterChart), Node(scatterElement), Node(scatterPlotArea), OfficeChartType.Scatter, 2, NoNode })!;

        var radarElement = new RadarChart(new RadarStyle { Val = RadarStyleValues.Standard });
        var radarPlotArea = new PlotArea(radarElement);
        var radarChart = new Chart(radarPlotArea);
        var radarLayout = (OfficeChartLayout?)method.Invoke(null, new object[] { Node(radarChart), Node(radarElement), Node(radarPlotArea), OfficeChartType.Radar, 3, NoNode })!;

        Assert.NotNull(scatterLayout);
        Assert.False(scatterLayout!.ConnectScatterPoints);
        Assert.NotNull(radarLayout);
        Assert.False(radarLayout!.FillRadarSeries);
    }

    [Fact]
    public void FlowDrawing_RendersScatterXAxisLabelsFromNumericValues() {
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.Scatter, new OfficeChartData(
                new[] { "Alpha", "Beta", "Gamma" },
                new[] {
                    new OfficeSeries("Actual", new[] { 3D, 4D, 5D }) { XValues = new[] { 1D, 10D, 100D } }
                })) {
            Name = "Scatter",
            Title = "Scatter Axis",
            Width = global::OfficeIMO.OfficeLength.Points(320D),
            Height = global::OfficeIMO.OfficeLength.Points(190D)
        });

        var labels = drawing.Elements.OfType<OfficeDrawingText>().Select(text => text.Text).ToList();

        Assert.Contains("1", labels);
        Assert.Contains("100", labels);
        Assert.DoesNotContain("Alpha", labels);
        Assert.DoesNotContain("Beta", labels);
        Assert.DoesNotContain("Gamma", labels);
    }

    [Fact]
    public void FlowDrawing_HonorsMarkerOnlyScatterLayout() {
        OfficeColor seriesColor = OfficeColor.Parse("#2563EB");
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.Scatter, new OfficeChartData(
                new[] { "1", "2", "3" },
                new[] {
                    new OfficeSeries("Actual", new[] { 10D, 12D, 11D }) { XValues = new[] { 1D, 2D, 3D }, Color = seriesColor }
                })) {
            Name = "Marker scatter",
            Title = "Marker Scatter",
            Width = global::OfficeIMO.OfficeLength.Points(320D),
            Height = global::OfficeIMO.OfficeLength.Points(190D),
            Layout = new OfficeChartLayout() { ConnectScatterPoints = false }
        });

        Assert.DoesNotContain(drawing.Shapes, shape =>
            shape.Shape.Kind == OfficeShapeKind.Line &&
            shape.Shape.StrokeColor == seriesColor &&
            shape.Shape.StrokeWidth == 1.25D);
        Assert.Contains(drawing.Shapes, shape =>
            shape.Shape.Kind == OfficeShapeKind.Ellipse &&
            shape.Shape.FillColor == seriesColor);
    }

    [Fact]
    public void FlowDrawing_HonorsAuthoredSeriesStrokeWidth() {
        OfficeColor seriesColor = OfficeColor.Parse("#2563EB");
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.Line, new OfficeChartData(
                new[] { "Jan", "Feb", "Mar" },
                new[] {
                    new OfficeSeries("Actual", new[] { 10D, 14D, 12D }) {
                        Color = seriesColor,
                        ShowMarkers = false,
                        StrokeWidth = global::OfficeIMO.OfficeLength.Points(4D)
                    }
                })) {
            Name = "Line width",
            Title = "Line Width",
            Width = global::OfficeIMO.OfficeLength.Points(320D),
            Height = global::OfficeIMO.OfficeLength.Points(190D)
        });

        Assert.Contains(drawing.Shapes, shape =>
            shape.Shape.Kind == OfficeShapeKind.Line &&
            shape.Shape.StrokeColor == seriesColor &&
            shape.Shape.StrokeWidth == 4D);
    }

    [Fact]
    public void FlowDrawing_HonorsAuthoredSeriesStrokeDashStyle() {
        OfficeColor seriesColor = OfficeColor.Parse("#2563EB");
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.Line, new OfficeChartData(
                new[] { "Jan", "Feb", "Mar" },
                new[] {
                    new OfficeSeries("Actual", new[] { 10D, 14D, 12D }) {
                        Color = seriesColor,
                        ShowMarkers = false,
                        StrokeWidth = global::OfficeIMO.OfficeLength.Points(4D),
                        StrokeDashStyle = OfficeStrokeDashStyle.DashDot
                    }
                })) {
            Name = "Line dash",
            Title = "Line Dash",
            Width = global::OfficeIMO.OfficeLength.Points(320D),
            Height = global::OfficeIMO.OfficeLength.Points(190D)
        });

        Assert.Contains(drawing.Shapes, shape =>
            shape.Shape.Kind == OfficeShapeKind.Line &&
            shape.Shape.StrokeColor == seriesColor &&
            shape.Shape.StrokeWidth == 4D &&
            shape.Shape.StrokeDashStyle == OfficeStrokeDashStyle.DashDot);
    }

    [Fact]
    public void FlowDrawing_RendersPlusAndXMarkersAsSharedLineShapes() {
        OfficeColor plusColor = OfficeColor.Parse("#F97316");
        OfficeColor xColor = OfficeColor.Parse("#7C3AED");
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.Line, new OfficeChartData(
                new[] { "Jan", "Feb", "Mar" },
                new[] {
                    new OfficeSeries("Plus", new[] { 10D, 14D, 12D }) {
                        Color = OfficeColor.Parse("#2563EB"),
                        ShowMarkers = true,
                        ConnectLine = false,
                        MarkerSize = global::OfficeIMO.OfficeLength.Points(12),
                        MarkerShape = OfficeChartMarkerShape.Plus,
                        MarkerOutlineColor = plusColor,
                        MarkerOutlineWidth = global::OfficeIMO.OfficeLength.Points(2D)
                    },
                    new OfficeSeries("X", new[] { 12D, 16D, 13D }) {
                        Color = OfficeColor.Parse("#16A34A"),
                        ShowMarkers = true,
                        ConnectLine = false,
                        MarkerSize = global::OfficeIMO.OfficeLength.Points(12),
                        MarkerShape = OfficeChartMarkerShape.X,
                        MarkerOutlineColor = xColor,
                        MarkerOutlineWidth = global::OfficeIMO.OfficeLength.Points(2D)
                    }
                })) {
            Name = "Marker symbols",
            Title = "Marker Symbols",
            Width = global::OfficeIMO.OfficeLength.Points(320D),
            Height = global::OfficeIMO.OfficeLength.Points(190D)
        });

        Assert.True(drawing.Shapes.Count(shape =>
            shape.Shape.Kind == OfficeShapeKind.Line &&
            shape.Shape.StrokeColor == plusColor &&
            shape.Shape.StrokeWidth == 2D) >= 2);
        Assert.True(drawing.Shapes.Count(shape =>
            shape.Shape.Kind == OfficeShapeKind.Line &&
            shape.Shape.StrokeColor == xColor &&
            shape.Shape.StrokeWidth == 2D) >= 2);
    }

    [Fact]
    public void FlowDrawing_RendersDashDotAndStarMarkersAsSharedShapes() {
        OfficeColor dashColor = OfficeColor.Parse("#DC2626");
        OfficeColor dotColor = OfficeColor.Parse("#059669");
        OfficeColor starColor = OfficeColor.Parse("#F59E0B");
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.Line, new OfficeChartData(
                new[] { "Jan", "Feb", "Mar" },
                new[] {
                    new OfficeSeries("Dash", new[] { 10D, 14D, 12D }) {
                        Color = OfficeColor.Parse("#2563EB"),
                        ShowMarkers = true,
                        ConnectLine = false,
                        MarkerSize = global::OfficeIMO.OfficeLength.Points(12),
                        MarkerShape = OfficeChartMarkerShape.Dash,
                        MarkerOutlineColor = dashColor,
                        MarkerOutlineWidth = global::OfficeIMO.OfficeLength.Points(2D)
                    },
                    new OfficeSeries("Dot", new[] { 12D, 16D, 13D }) {
                        Color = dotColor,
                        ShowMarkers = true,
                        ConnectLine = false,
                        MarkerSize = global::OfficeIMO.OfficeLength.Points(12),
                        MarkerShape = OfficeChartMarkerShape.Dot
                    },
                    new OfficeSeries("Star", new[] { 13D, 15D, 14D }) {
                        Color = starColor,
                        ShowMarkers = true,
                        ConnectLine = false,
                        MarkerSize = global::OfficeIMO.OfficeLength.Points(12),
                        MarkerShape = OfficeChartMarkerShape.Star
                    }
                })) {
            Name = "More marker symbols",
            Title = "More Marker Symbols",
            Width = global::OfficeIMO.OfficeLength.Points(320D),
            Height = global::OfficeIMO.OfficeLength.Points(190D)
        });

        Assert.True(drawing.Shapes.Count(shape =>
            shape.Shape.Kind == OfficeShapeKind.Line &&
            shape.Shape.StrokeColor == dashColor &&
            shape.Shape.StrokeWidth == 2D) >= 3);
        Assert.True(drawing.Shapes.Count(shape =>
            shape.Shape.Kind == OfficeShapeKind.Ellipse &&
            shape.Shape.FillColor == dotColor) >= 3);
        Assert.True(drawing.Shapes.Count(shape =>
            shape.Shape.Kind == OfficeShapeKind.Polygon &&
            shape.Shape.FillColor == starColor) >= 3);
    }

    [Fact]
    public void FlowDrawing_HonorsLineRadarLayoutWithoutSeriesFill() {
        OfficeColor seriesColor = OfficeColor.Parse("#2563EB");
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.Radar, new OfficeChartData(
                new[] { "A", "B", "C" },
                new[] {
                    new OfficeSeries("Actual", new[] { 10D, 12D, 11D }) {
                        Color = seriesColor,
                        ShowMarkers = true,
                        StrokeDashStyle = OfficeStrokeDashStyle.DashDot
                    }
                })) {
            Name = "Line radar",
            Title = "Line Radar",
            Width = global::OfficeIMO.OfficeLength.Points(320D),
            Height = global::OfficeIMO.OfficeLength.Points(190D),
            Layout = new OfficeChartLayout() { FillRadarSeries = false }
        });

        Assert.DoesNotContain(drawing.Shapes, shape =>
            shape.Shape.Kind == OfficeShapeKind.Polygon &&
            shape.Shape.FillColor == seriesColor);
        Assert.Contains(drawing.Shapes, shape =>
            shape.Shape.Kind == OfficeShapeKind.Polygon &&
            shape.Shape.StrokeColor == seriesColor &&
            shape.Shape.StrokeDashStyle == OfficeStrokeDashStyle.DashDot &&
            !shape.Shape.FillColor.HasValue);

        string svg = OfficeDrawingSvgExporter.ToSvg(drawing);
        Assert.Contains("stroke-dasharray=\"", svg, System.StringComparison.Ordinal);
    }

    [Fact]
    public void FlowDrawing_HonorsSuppressedGridLines() {
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.ColumnClustered, new OfficeChartData(
                new[] { "Q1", "Q2", "Q3" },
                new[] {
                    new OfficeSeries("Actual", new[] { 10D, 12D, 11D })
                })) {
            Name = "No grid",
            Title = "No Grid",
            Width = global::OfficeIMO.OfficeLength.Points(320D),
            Height = global::OfficeIMO.OfficeLength.Points(190D),
            Style = new OfficeChartStyle() { ShowGridlines = false }
        });

        Assert.DoesNotContain(drawing.Shapes, shape =>
            shape.Shape.Kind == OfficeShapeKind.Line &&
            shape.Shape.StrokeWidth == 0.5D);
    }

    [Fact]
    public void FlowDrawing_AppliesScalingCommasInDataLabelNumberFormats() {
        MethodInfo method = typeof(OfficeChartDrawingRenderer).GetMethod("FormatDataLabelValue", BindingFlags.NonPublic | BindingFlags.Static)!;

        string thousands = (string)method.Invoke(null, new object?[] { 1234567D, "#,##0," })!;
        string millions = (string)method.Invoke(null, new object?[] { 1234567D, "0.0,," })!;
        string literalSuffix = (string)method.Invoke(null, new object?[] { 1234567D, "#,##0, \"K\"" })!;

        Assert.Equal("1,235", thousands);
        Assert.Equal("1.2", millions);
        Assert.Equal("1,235 K", literalSuffix);
    }


    [Fact]
    public void FlowDrawing_SelectsSignedNumberFormatSectionWithoutSplittingAllSeparators() {
        MethodInfo method = typeof(OfficeChartDrawingRenderer).GetMethod("FormatDataLabelValue", BindingFlags.NonPublic | BindingFlags.Static)!;
        string semicolonHeavyFormat = "0; -0 ; zero" + new string(';', 100000);

        string positive = (string)method.Invoke(null, new object?[] { 12D, semicolonHeavyFormat })!;
        string negative = (string)method.Invoke(null, new object?[] { -12D, semicolonHeavyFormat })!;
        string zero = (string)method.Invoke(null, new object?[] { 0D, semicolonHeavyFormat })!;

        Assert.Equal("12", positive);
        Assert.Equal("-12", negative);
        Assert.Equal("0", zero);
    }

    [Fact]
    public void FlowDrawing_IgnoresBracketDirectivesInDataLabelNumberFormatsLinearly() {
        MethodInfo method = typeof(OfficeChartDrawingRenderer).GetMethod("FormatDataLabelValue", BindingFlags.NonPublic | BindingFlags.Static)!;
        string unmatchedPrefixFormat = new string('[', 512) + "0";
        string directivePrefix = (string)method.Invoke(null, new object?[] { 123D, "[Red]$0" })!;
        string unmatchedPrefix = (string)method.Invoke(null, new object?[] { 123D, unmatchedPrefixFormat })!;

        Assert.Equal("$123", directivePrefix);
        Assert.Equal(new string('[', 512) + "123", unmatchedPrefix);
    }

    [Fact]
    public void FlowDrawing_DropsOversizedChartNumberFormatsFromLayout() {
        string oversized = "\"" + new string('x', 2048) + "\"0";

        var layout = new OfficeChartLayout() {
            DataLabelNumberFormat = oversized,
            AxisNumberFormat = oversized,
            HorizontalAxisNumberFormat = oversized,
            VerticalAxisNumberFormat = oversized,
            CategoryAxisNumberFormat = oversized
        };

        Assert.Null(layout.DataLabelNumberFormat);
        Assert.Null(layout.AxisNumberFormat);
        Assert.Null(layout.HorizontalAxisNumberFormat);
        Assert.Null(layout.VerticalAxisNumberFormat);
        Assert.Null(layout.CategoryAxisNumberFormat);
    }

    [Fact]
    public void FlowDrawing_FallsBackForOversizedChartNumberFormatsBeforeParsingAffixes() {
        MethodInfo method = typeof(OfficeChartDrawingRenderer).GetMethod("FormatDataLabelValue", BindingFlags.NonPublic | BindingFlags.Static)!;
        string oversized = "\"" + new string('x', 2048) + "\"0";

        string formatted = (string)method.Invoke(null, new object?[] { 123D, oversized })!;

        Assert.Equal("123", formatted);
        Assert.DoesNotContain("x", formatted);
    }

    [Fact]
    public void FlowDrawing_AppliesNumberFormatsToPercentDataLabels() {
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.Pie, new OfficeChartData(
                new[] { "Passed", "Failed" },
                new[] {
                    new OfficeSeries("Results", new[] { 1D, 0D })
                })) {
            Name = "Percent labels",
            Title = "Percent Labels",
            Width = global::OfficeIMO.OfficeLength.Points(320D),
            Height = global::OfficeIMO.OfficeLength.Points(190D),
            Layout = new OfficeChartLayout() {
                ShowDataLabels = true,
                ShowDataLabelPercentages = true,
                DataLabelNumberFormat = "0.00%"
            }
        });

        Assert.Contains(drawing.Elements.OfType<OfficeDrawingText>(), label => label.Text == "100.00%");
        Assert.Contains(drawing.Elements.OfType<OfficeDrawingText>(), label => label.Text == "0.00%");
    }

    [Fact]
    public void FlowDrawing_RendersOptInPieDataLabelsIncludingZeroValues() {
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.Pie, new OfficeChartData(
                new[] { "Passed", "Failed", "Skipped" },
                new[] {
                    new OfficeSeries("Results", new[] { 1D, 0D, 0D })
                })) {
            Name = "Pie labels",
            Title = "Rule Results",
            Width = global::OfficeIMO.OfficeLength.Points(320D),
            Height = global::OfficeIMO.OfficeLength.Points(190D),
            Layout = new OfficeChartLayout() {
                ShowDataLabels = true,
                ShowDataLabelValues = true,
                ShowDataLabelPercentages = true
            }
        });

        var labels = drawing.Elements.OfType<OfficeDrawingText>().ToList();

        OfficeDrawingText positiveLabel = Assert.Single(labels, label => label.Text == "1; 100%");
        var zeroLabels = labels.Where(label => label.Text == "0; 0%").ToList();
        Assert.Equal(2, zeroLabels.Count);
        Assert.Equal(OfficeColor.White, positiveLabel.Color);
        Assert.All(zeroLabels, label => Assert.Equal(OfficeColor.White, label.Color));
        Assert.All(zeroLabels, label => Assert.True(label.Y < positiveLabel.Y, "Zero-value pie labels should stay separated from the dominant-slice label."));
    }

    [Fact]
    public void FlowDrawing_RendersOptInCartesianDataLabels() {
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.ColumnClustered, new OfficeChartData(
                new[] { "Q1", "Q2" },
                new[] {
                    new OfficeSeries("Actual", new[] { 10D, 20D })
                })) {
            Name = "Column labels",
            Title = "Revenue Labels",
            Width = global::OfficeIMO.OfficeLength.Points(300D),
            Height = global::OfficeIMO.OfficeLength.Points(180D),
            Layout = new OfficeChartLayout() {
                ShowDataLabels = true,
                ShowDataLabelValues = true,
                ShowDataLabelCategoryNames = true
            }
        });

        var labels = drawing.Elements.OfType<OfficeDrawingText>().ToList();
        OfficeDrawingText q1DataLabel = Assert.Single(labels, label => label.Text == "Q1; 10");
        OfficeDrawingText q2DataLabel = Assert.Single(labels, label => label.Text == "Q2; 20");
        OfficeDrawingText q1AxisLabel = Assert.Single(labels, label => label.Text == "Q1");

        Assert.True(q1DataLabel.Y < q1AxisLabel.Y, "Expected column data labels to sit near the plotted values, not on the category axis.");
        Assert.True(q2DataLabel.Y < q1AxisLabel.Y, "Expected column data labels to sit near the plotted values, not on the category axis.");
    }

    [Fact]
    public void FlowDrawing_FormatsDataLabelValuesWhenRequested() {
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.ColumnClustered, new OfficeChartData(
                new[] { "Q1", "Q2" },
                new[] {
                    new OfficeSeries("Actual", new[] { 1234.5D, 9876.5D })
                })) {
            Name = "Formatted labels",
            Title = "Formatted Labels",
            Width = global::OfficeIMO.OfficeLength.Points(320D),
            Height = global::OfficeIMO.OfficeLength.Points(190D),
            Layout = new OfficeChartLayout() {
                ShowDataLabels = true,
                ShowDataLabelValues = true,
                ShowDataLabelCategoryNames = true,
                DataLabelNumberFormat = "#,##0.0"
            }
        });

        var labels = drawing.Elements.OfType<OfficeDrawingText>().Select(label => label.Text).ToList();

        Assert.Contains("Q1; 1,234.5", labels);
        Assert.Contains("Q2; 9,876.5", labels);
    }

    [Fact]
    public void FlowDrawing_FormatsValueAxisLabelsWhenRequested() {
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.ColumnClustered, new OfficeChartData(
                new[] { "Q1", "Q2" },
                new[] {
                    new OfficeSeries("Actual", new[] { 1000D, 2000D })
                })) {
            Name = "Formatted axis",
            Title = "Formatted Axis",
            Width = global::OfficeIMO.OfficeLength.Points(320D),
            Height = global::OfficeIMO.OfficeLength.Points(190D),
            Layout = new OfficeChartLayout() { AxisNumberFormat = "#,##0.0" }
        });

        var labels = drawing.Elements.OfType<OfficeDrawingText>().Select(label => label.Text).ToList();

        Assert.Contains("0.0", labels);
        Assert.Contains("500.0", labels);
        Assert.Contains("1,000.0", labels);
        Assert.Contains("1,500.0", labels);
        Assert.Contains("2,000.0", labels);
    }

    [Fact]
    public void FlowDrawing_RendersAxisTitlesWhenRequested() {
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.ColumnClustered, new OfficeChartData(
                new[] { "Q1", "Q2" },
                new[] {
                    new OfficeSeries("Actual", new[] { 10D, 20D })
                })) {
            Name = "Axis titles",
            Title = "Axis Titles",
            Width = global::OfficeIMO.OfficeLength.Points(320D),
            Height = global::OfficeIMO.OfficeLength.Points(190D),
            Layout = new OfficeChartLayout() {
                CategoryAxisTitle = "Quarter",
                ValueAxisTitle = "Revenue"
            }
        });

        var labels = drawing.Elements.OfType<OfficeDrawingText>().ToList();
        OfficeDrawingText categoryTitle = Assert.Single(labels, label => label.Text == "Quarter");
        OfficeDrawingText valueTitle = Assert.Single(labels, label => label.Text == "Revenue");

        Assert.True(categoryTitle.Y > valueTitle.Y, "Expected horizontal axis title below the plot and value axis title near the value-axis labels.");
        Assert.Equal(OfficeAlignment.Center, categoryTitle.Alignment);
        Assert.Equal(OfficeAlignment.Center, valueTitle.Alignment);
        Assert.Equal(-90D, valueTitle.RotationDegrees);
    }

    [Fact]
    public void FlowDrawing_UsesRequestedCartesianDataLabelPosition() {
        var data = new OfficeChartData(
            new[] { "Q1", "Q2" },
            new[] {
                new OfficeSeries("Actual", new[] { 10D, 20D })
            });
        var outsideDrawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.ColumnClustered, data) {
            Name = "Outside labels",
            Title = "Outside Labels",
            Width = global::OfficeIMO.OfficeLength.Points(300D),
            Height = global::OfficeIMO.OfficeLength.Points(180D),
            Layout = new OfficeChartLayout() {
                ShowDataLabels = true,
                ShowDataLabelValues = true,
                ShowDataLabelCategoryNames = true,
                DataLabelPosition = OfficeChartDataLabelPosition.OutsideEnd
            }
        });
        var centerDrawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.ColumnClustered, data) {
            Name = "Center labels",
            Title = "Center Labels",
            Width = global::OfficeIMO.OfficeLength.Points(300D),
            Height = global::OfficeIMO.OfficeLength.Points(180D),
            Layout = new OfficeChartLayout() {
                ShowDataLabels = true,
                ShowDataLabelValues = true,
                ShowDataLabelCategoryNames = true,
                DataLabelPosition = OfficeChartDataLabelPosition.Center
            }
        });

        OfficeDrawingText outsideLabel = outsideDrawing.Elements.OfType<OfficeDrawingText>().Single(label => label.Text == "Q2; 20");
        OfficeDrawingText centerLabel = centerDrawing.Elements.OfType<OfficeDrawingText>().Single(label => label.Text == "Q2; 20");

        Assert.True(centerLabel.Y > outsideLabel.Y + 10D, "Expected centered data labels to move inside the plotted column.");
    }

    [Fact]
    public void FlowDrawing_RendersSinglePointLineChartMarker() {
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.Line, new OfficeChartData(
                new[] { "Only" },
                new[] {
                    new OfficeSeries("Actual", new[] { 42D })
                })) {
            Name = "Single point",
            Title = "Line Marker",
            Width = global::OfficeIMO.OfficeLength.Points(220D),
            Height = global::OfficeIMO.OfficeLength.Points(140D)
        });

        Assert.Contains(drawing.Shapes, shape =>
            shape.Shape.Kind == OfficeShapeKind.Ellipse &&
            shape.Shape.Width == 4D &&
            shape.Shape.Height == 4D);
    }

    [Fact]
    public void FlowDrawing_CanSuppressLineChartMarkers() {
        OfficeChartData data = new OfficeChartData(
            new[] { "Q1", "Q2", "Q3" },
            new[] {
                new OfficeSeries("Actual", new[] { 12D, 18D, 24D }) { ShowMarkers = true }
            });
        OfficeDrawing visibleDrawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.Line, data) {
            Name = "Line markers",
            Title = "Line Markers",
            Width = global::OfficeIMO.OfficeLength.Points(300D),
            Height = global::OfficeIMO.OfficeLength.Points(180D)
        });
        OfficeDrawing suppressedDrawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.Line, data) {
            Name = "Line no markers",
            Title = "Line No Markers",
            Width = global::OfficeIMO.OfficeLength.Points(300D),
            Height = global::OfficeIMO.OfficeLength.Points(180D),
            Layout = new OfficeChartLayout() { ShowMarkers = false }
        });

        int visibleMarkers = visibleDrawing.Shapes.Count(shape => shape.Shape.Kind == OfficeShapeKind.Ellipse && shape.Shape.Width == 4D && shape.Shape.Height == 4D);
        int suppressedMarkers = suppressedDrawing.Shapes.Count(shape => shape.Shape.Kind == OfficeShapeKind.Ellipse && shape.Shape.Width == 4D && shape.Shape.Height == 4D);

        Assert.Equal(3, visibleMarkers);
        Assert.Equal(0, suppressedMarkers);
    }

    [Fact]
    public void FlowDrawing_RendersSingleCategoryBarChart() {
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.ColumnClustered, new OfficeChartData(
                new[] { "Only" },
                new[] {
                    new OfficeSeries("Actual", new[] { 42D })
                })) {
            Name = "Single bar",
            Title = "One Category",
            Width = global::OfficeIMO.OfficeLength.Points(220D),
            Height = global::OfficeIMO.OfficeLength.Points(140D)
        });

        Assert.Contains(drawing.Shapes, shape =>
            shape.Shape.Kind == OfficeShapeKind.Rectangle &&
            shape.Shape.Width > 2D &&
            shape.Shape.Height > 2D &&
            shape.Shape.FillColor.HasValue &&
            shape.Shape.StrokeWidth == 0D);
    }

    [Fact]
    public void FlowDrawing_RendersPlotAreaFillAndBorderWhenRequested() {
        OfficeColor plotFill = OfficeColor.Parse("#fff2cc");
        OfficeColor plotBorder = OfficeColor.Parse("#7f6000");

        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.ColumnClustered, new OfficeChartData(
                new[] { "Q1", "Q2" },
                new[] {
                    new OfficeSeries("Actual", new[] { 10D, 20D })
                })) {
            Name = "Plot style",
            Title = "Plot Style",
            Width = global::OfficeIMO.OfficeLength.Points(320D),
            Height = global::OfficeIMO.OfficeLength.Points(190D),
            Style = new OfficeChartStyle() {
                PlotAreaBackgroundColor = plotFill,
                PlotAreaBorderColor = plotBorder
            }
        });

        Assert.Contains(drawing.Shapes, shape =>
            shape.Shape.Kind == OfficeShapeKind.Rectangle &&
            shape.Shape.Width > 100D &&
            shape.Shape.Height > 50D &&
            shape.Shape.FillColor == plotFill &&
            shape.Shape.StrokeColor == plotBorder &&
            shape.Shape.StrokeWidth > 0D);
    }

    [Fact]
    public void FlowDrawing_RendersChartAndPlotAreaBorderWidthAndDash() {
        OfficeColor chartBorder = OfficeColor.Parse("#404040");
        OfficeColor plotBorder = OfficeColor.Parse("#00b0f0");

        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.ColumnClustered, new OfficeChartData(
                new[] { "Q1", "Q2" },
                new[] {
                    new OfficeSeries("Actual", new[] { 10D, 20D })
                })) {
            Name = "Area borders",
            Title = "Area Borders",
            Width = global::OfficeIMO.OfficeLength.Points(320D),
            Height = global::OfficeIMO.OfficeLength.Points(190D),
            Style = new OfficeChartStyle() {
                BorderColor = OfficeChartValues.Or(chartBorder, OfficeChartStyle.Default.BorderColor),
                PlotAreaBorderColor = plotBorder,
                ChartBorderWidth = OfficeLength.Points(3D),
                PlotAreaBorderWidth = OfficeLength.Points(2D),
                ChartBorderDashStyle = OfficeStrokeDashStyle.DashDot,
                PlotAreaBorderDashStyle = OfficeStrokeDashStyle.Dot
            }
        });

        Assert.Contains(drawing.Shapes, shape =>
            shape.Shape.Kind == OfficeShapeKind.Rectangle &&
            shape.Shape.StrokeColor == chartBorder &&
            shape.Shape.StrokeWidth == 3D &&
            shape.Shape.StrokeDashStyle == OfficeStrokeDashStyle.DashDot);
        Assert.Contains(drawing.Shapes, shape =>
            shape.Shape.Kind == OfficeShapeKind.Rectangle &&
            shape.Shape.StrokeColor == plotBorder &&
            shape.Shape.StrokeWidth == 2D &&
            shape.Shape.StrokeDashStyle == OfficeStrokeDashStyle.Dot);
    }

    [Fact]
    public void FlowDrawing_RendersCustomAxisAndGridLineColors() {
        OfficeColor categoryAxisColor = OfficeColor.Parse("#ff0000");
        OfficeColor valueAxisColor = OfficeColor.Parse("#0000ff");
        OfficeColor categoryGridLineColor = OfficeColor.Parse("#00b0f0");
        OfficeColor valueGridLineColor = OfficeColor.Parse("#00ff00");

        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.ColumnClustered, new OfficeChartData(
                new[] { "Q1", "Q2" },
                new[] {
                    new OfficeSeries("Actual", new[] { 10D, 20D })
                })) {
            Name = "Axis style",
            Title = "Axis Style",
            Width = global::OfficeIMO.OfficeLength.Points(320D),
            Height = global::OfficeIMO.OfficeLength.Points(190D),
            Style = new OfficeChartStyle() {
                CategoryAxisColor = categoryAxisColor,
                ValueAxisColor = valueAxisColor,
                CategoryAxisLineWidth = OfficeLength.Points(2D),
                ValueAxisLineWidth = OfficeLength.Points(3D),
                CategoryAxisLineDashStyle = OfficeStrokeDashStyle.Dot,
                ValueAxisLineDashStyle = OfficeStrokeDashStyle.DashDot,
                CategoryGridlineColor = categoryGridLineColor,
                ValueGridlineColor = valueGridLineColor,
                CategoryGridlineWidth = OfficeLength.Points(1.5D),
                ValueGridlineWidth = OfficeLength.Points(2.5D),
                CategoryGridlineDashStyle = OfficeStrokeDashStyle.Dash,
                ValueGridlineDashStyle = OfficeStrokeDashStyle.DashDotDot,
                ShowCategoryGridlines = true,
                ShowValueGridlines = true
            }
        });

        Assert.Contains(drawing.Shapes, shape =>
            shape.Shape.Kind == OfficeShapeKind.Line &&
            shape.Shape.StrokeColor == categoryAxisColor &&
            shape.Shape.StrokeWidth == 2D &&
            shape.Shape.StrokeDashStyle == OfficeStrokeDashStyle.Dot);
        Assert.Contains(drawing.Shapes, shape =>
            shape.Shape.Kind == OfficeShapeKind.Line &&
            shape.Shape.StrokeColor == valueAxisColor &&
            shape.Shape.StrokeWidth == 3D &&
            shape.Shape.StrokeDashStyle == OfficeStrokeDashStyle.DashDot);
        Assert.Contains(drawing.Shapes, shape =>
            shape.Shape.Kind == OfficeShapeKind.Line &&
            shape.Shape.StrokeColor == categoryGridLineColor &&
            shape.Shape.StrokeWidth == 1.5D &&
            shape.Shape.StrokeDashStyle == OfficeStrokeDashStyle.Dash);
        Assert.Contains(drawing.Shapes, shape =>
            shape.Shape.Kind == OfficeShapeKind.Line &&
            shape.Shape.StrokeColor == valueGridLineColor &&
            shape.Shape.StrokeWidth == 2.5D &&
            shape.Shape.StrokeDashStyle == OfficeStrokeDashStyle.DashDotDot);
    }

    [Fact]
    public void FlowDrawing_RendersBarChartPointColors() {
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.ColumnClustered, new OfficeChartData(
                new[] { "Q1", "Q2" },
                new[] {
                    new OfficeSeries("Actual", new[] { 10D, 20D }) {
                        Color = OfficeColor.Black,
                        PointColors = new OfficeColor?[] { OfficeColor.Parse("#2FB344"), OfficeColor.Parse("#F76707") }
                    }
                })) {
            Name = "Point colors",
            Title = "Per Point",
            Width = global::OfficeIMO.OfficeLength.Points(220D),
            Height = global::OfficeIMO.OfficeLength.Points(140D)
        });

        var barColors = drawing.Shapes
            .Where(shape => shape.Shape.Kind == OfficeShapeKind.Rectangle && shape.Shape.StrokeWidth == 0D)
            .Select(shape => shape.Shape.FillColor)
            .ToList();

        Assert.Contains(OfficeColor.Parse("#2FB344"), barColors);
        Assert.Contains(OfficeColor.Parse("#F76707"), barColors);
    }

    [Fact]
    public void FlowDrawing_RendersPieChartSeriesColorWhenPointColorsAreMissing() {
        OfficeColor seriesColor = OfficeColor.Parse("#CC3366");
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.Pie, new OfficeChartData(
                new[] { "Passed", "Failed" },
                new[] {
                    new OfficeSeries("Outcome", new[] { 42D, 30D }) {
                        Color = seriesColor
                    }
                })) {
            Name = "Pie series color",
            Title = "Pie Series",
            Width = global::OfficeIMO.OfficeLength.Points(260D),
            Height = global::OfficeIMO.OfficeLength.Points(180D)
        });

        Assert.Contains(drawing.Shapes, shape =>
            shape.Shape.Kind == OfficeShapeKind.Path &&
            shape.Shape.FillColor == seriesColor);
        Assert.Contains(drawing.Shapes, shape =>
            shape.Shape.Kind == OfficeShapeKind.Rectangle &&
            shape.Shape.FillColor == seriesColor &&
            shape.Shape.StrokeWidth == 0D);
    }

    [Fact]
    public void FlowDrawing_RendersTopPieLegendSwatchesWithPointColors() {
        OfficeColor passed = OfficeColor.Parse("#2FB344");
        OfficeColor failed = OfficeColor.Parse("#F76707");
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.Pie, new OfficeChartData(
                new[] { "Passed", "Failed" },
                new[] {
                    new OfficeSeries("Outcome", new[] { 42D, 30D }) {
                        Color = OfficeColor.Parse("#2563EB"),
                        PointColors = new OfficeColor?[] { passed, failed }
                    }
                })) {
            Name = "Pie point legend",
            Title = "Pie Legend",
            Width = global::OfficeIMO.OfficeLength.Points(260D),
            Height = global::OfficeIMO.OfficeLength.Points(180D),
            Layout = new OfficeChartLayout() {
                ShowLegend = true,
                LegendPosition = OfficeChartLegendPosition.Top
            }
        });

        var topLegendSwatches = drawing.Shapes
            .Where(shape => shape.Shape.Kind == OfficeShapeKind.Rectangle && shape.Shape.StrokeWidth == 0D && shape.Y < 30D)
            .Select(shape => shape.Shape.FillColor)
            .ToList();

        Assert.Contains(passed, topLegendSwatches);
        Assert.Contains(failed, topLegendSwatches);
    }

    [Fact]
    public void FlowDrawing_SuppressesHiddenPieCategoryLegendEntries() {
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.Pie, new OfficeChartData(
                new[] { "Passed", "Failed", "Skipped" },
                new[] {
                    new OfficeSeries("Outcome", new[] { 42D, 30D, 3D })
                })) {
            Name = "Pie hidden legend",
            Title = "Pie Legend",
            Width = global::OfficeIMO.OfficeLength.Points(260D),
            Height = global::OfficeIMO.OfficeLength.Points(180D),
            Layout = new OfficeChartLayout() { HiddenCategoryLegendIndexes = new[] { 1 } }
        });

        IReadOnlyList<string> labels = drawing.Elements.OfType<OfficeDrawingText>().Select(text => text.Text).ToArray();

        Assert.Contains("Passed", labels);
        Assert.DoesNotContain("Failed", labels);
        Assert.Contains("Skipped", labels);
    }

    [Fact]
    public void FlowDrawing_FiltersLargeHiddenPieCategoryLegendIndexesWithBoundedLookups() {
        string[] categories = Enumerable.Range(0, 240)
            .Select(index => "Slice " + index.ToString(System.Globalization.CultureInfo.InvariantCulture))
            .ToArray();
        double[] values = Enumerable.Repeat(1D, categories.Length).ToArray();
        var hiddenIndexes = new CountingReadOnlyCollection<int>(Enumerable.Range(0, 220).ToArray());

        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.Pie, new OfficeChartData(
                categories,
                new[] {
                    new OfficeSeries("Outcome", values)
                })) {
            Name = "Pie hidden legend lookup",
            Title = "Pie Legend",
            Width = global::OfficeIMO.OfficeLength.Points(300D),
            Height = global::OfficeIMO.OfficeLength.Points(200D),
            Layout = new OfficeChartLayout() {
                ShowLegend = true,
                LegendPosition = OfficeChartLegendPosition.Top,
                HiddenCategoryLegendIndexes = hiddenIndexes
            }
        });

        IReadOnlyList<string> labels = drawing.Elements.OfType<OfficeDrawingText>().Select(text => text.Text).ToArray();

        Assert.DoesNotContain("Slice 0", labels);
        Assert.Contains("Slice 220", labels);
        Assert.True(hiddenIndexes.EnumerationCount <= 4, "Hidden legend indexes should be materialized per legend pass, not searched once per category.");
    }

    [Fact]
    public void FlowDrawing_RendersTopPieLegendSwatchesWithSourceCategoryIndexes() {
        OfficeChartStyle style = OfficeChartStyle.Default;
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.Pie, new OfficeChartData(
                new[] { "Hidden", "Passed", "Failed" },
                new[] {
                    new OfficeSeries("Outcome", new[] { 1D, 42D, 30D })
                })) {
            Name = "Pie hidden legend colors",
            Title = "Pie Legend",
            Width = global::OfficeIMO.OfficeLength.Points(260D),
            Height = global::OfficeIMO.OfficeLength.Points(180D),
            Style = style,
            Layout = new OfficeChartLayout() {
                ShowLegend = true,
                LegendPosition = OfficeChartLegendPosition.Top,
                HiddenCategoryLegendIndexes = new[] { 0 }
            }
        });

        var topLegendSwatches = drawing.Shapes
            .Where(shape => shape.Shape.Kind == OfficeShapeKind.Rectangle && shape.Shape.StrokeWidth == 0D && shape.Y < 30D)
            .Select(shape => shape.Shape.FillColor)
            .ToList();

        Assert.DoesNotContain(style.GetSeriesColor(0), topLegendSwatches);
        Assert.Contains(style.GetSeriesColor(1), topLegendSwatches);
        Assert.Contains(style.GetSeriesColor(2), topLegendSwatches);
    }

    [Fact]
    public void FlowDrawing_RendersDoughnutChartSeriesColorWhenPointColorsAreMissing() {
        OfficeColor seriesColor = OfficeColor.Parse("#CC3366");
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.Doughnut, new OfficeChartData(
                new[] { "Passed", "Failed" },
                new[] {
                    new OfficeSeries("Outcome", new[] { 42D, 30D }) {
                        Color = seriesColor
                    }
                })) {
            Name = "Doughnut series color",
            Title = "Doughnut Series",
            Width = global::OfficeIMO.OfficeLength.Points(260D),
            Height = global::OfficeIMO.OfficeLength.Points(180D)
        });

        Assert.Contains(drawing.Shapes, shape =>
            shape.Shape.Kind == OfficeShapeKind.Path &&
            shape.Shape.FillColor == seriesColor);
        Assert.Contains(drawing.Shapes, shape =>
            shape.Shape.Kind == OfficeShapeKind.Rectangle &&
            shape.Shape.FillColor == seriesColor &&
            shape.Shape.StrokeWidth == 0D);
    }

    [Fact]
    public void FlowDrawing_KeepsDoughnutDataLabelsOnSourceSeriesIndexes() {
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.Doughnut, new OfficeChartData(
                new[] { "Passed", "Failed" },
                new[] {
                    new OfficeSeries("Empty", new[] { 0D, 0D }),
                    new OfficeSeries("Outcome", new[] { 42D, 30D })
                })) {
            Name = "Doughnut source labels",
            Title = "Doughnut Labels",
            Width = global::OfficeIMO.OfficeLength.Points(260D),
            Height = global::OfficeIMO.OfficeLength.Points(180D),
            Layout = new OfficeChartLayout() {
                ShowLegend = false,
                ShowDataLabels = true,
                ShowDataLabelValues = true,
                DataLabelSeriesIndexes = new[] { 1 }
            }
        });

        IReadOnlyList<string> labels = drawing.Elements.OfType<OfficeDrawingText>().Select(text => text.Text).ToArray();

        Assert.Contains("42", labels);
        Assert.Contains("30", labels);
    }

    [Fact]
    public void FlowDrawing_ClampsTinyChartCanvasesBeforeLayout() {
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.ColumnClustered, new OfficeChartData(
                new[] { "Q1" },
                new[] {
                    new OfficeSeries("Actual", new[] { 1D })
                })) {
            Name = "Tiny chart",
            Title = "Tiny",
            Width = global::OfficeIMO.OfficeLength.Points(50D),
            Height = global::OfficeIMO.OfficeLength.Points(40D)
        });

        Assert.True(drawing.Width >= 240D);
        Assert.True(drawing.Height >= 150D);
    }

    [Fact]
    public void FlowDrawing_RendersLineChartPointColorsOnMarkers() {
        OfficeColor highlight = OfficeColor.Parse("#F76707");
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.Line, new OfficeChartData(
                new[] { "Q1", "Q2", "Q3" },
                new[] {
                    new OfficeSeries("Actual", new[] { 10D, 20D, 14D }) {
                        Color = OfficeColor.Parse("#2563EB"),
                        PointColors = new OfficeColor?[] { null, highlight, null }
                    }
                })) {
            Name = "Line point colors",
            Title = "Line Points",
            Width = global::OfficeIMO.OfficeLength.Points(260D),
            Height = global::OfficeIMO.OfficeLength.Points(160D)
        });

        Assert.Contains(drawing.Shapes, shape =>
            shape.Shape.Kind == OfficeShapeKind.Ellipse &&
            shape.Shape.Width == 4D &&
            shape.Shape.Height == 4D &&
            shape.Shape.FillColor == highlight &&
            shape.Shape.StrokeColor == highlight);
    }

    [Fact]
    public void FlowDrawing_RendersZeroValueBarDataLabels() {
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.ColumnClustered, new OfficeChartData(
                new[] { "Q1" },
                new[] { new OfficeSeries("Actual", new[] { 0D }) })) {
            Name = "Zero label chart",
            Title = "Zero Labels",
            Width = global::OfficeIMO.OfficeLength.Points(260D),
            Height = global::OfficeIMO.OfficeLength.Points(160D),
            Layout = new OfficeChartLayout() {
                ShowDataLabels = true,
                ShowDataLabelValues = true
            }
        });

        Assert.Contains(drawing.Elements.OfType<OfficeDrawingText>(), text => text.Text == "0");
        Assert.DoesNotContain(drawing.Shapes, shape =>
            shape.Shape.Kind == OfficeShapeKind.Rectangle &&
            shape.Shape.Width > 8D &&
            shape.Shape.Height <= 1.1D &&
            shape.Shape.StrokeWidth == 0D &&
            shape.Shape.FillColor.HasValue);
    }

    [Fact]
    public void FlowDrawing_PreservesBlankChartValuesAsGaps() {
        OfficeColor seriesColor = OfficeColor.Parse("#2563EB");
        var layout = new OfficeChartLayout() {
            ShowLegend = false,
            ShowDataLabels = true,
            ShowDataLabelValues = true,
            ShowDataLabelCategoryNames = true
        };
        OfficeDrawing columnDrawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.ColumnClustered, new OfficeChartData(
                new[] { "Q1", "Blank", "Q3", "Zero" },
                new[] { new OfficeSeries("Actual", new[] { 10D, double.NaN, 20D, 0D }) { Color = seriesColor } })) {
            Name = "Blank column values",
            Title = "Blank Values",
            Width = global::OfficeIMO.OfficeLength.Points(320D),
            Height = global::OfficeIMO.OfficeLength.Points(190D),
            Layout = layout
        });

        var columnBars = columnDrawing.Shapes
            .Where(shape =>
                shape.Shape.Kind == OfficeShapeKind.Rectangle &&
                shape.Shape.FillColor == seriesColor &&
                shape.Shape.StrokeWidth == 0D &&
                shape.Shape.Height > 2D)
            .ToList();
        var columnLabels = columnDrawing.Elements.OfType<OfficeDrawingText>().Select(text => text.Text).ToList();

        Assert.Equal(2, columnBars.Count);
        Assert.Contains("Zero; 0", columnLabels);
        Assert.DoesNotContain(columnLabels, label => label.Contains("NaN", StringComparison.Ordinal));

        OfficeDrawing lineDrawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.Line, new OfficeChartData(
                new[] { "Q1", "Blank", "Q3" },
                new[] { new OfficeSeries("Actual", new[] { 10D, double.NaN, 20D }) { Color = seriesColor } })) {
            Name = "Blank line values",
            Title = "Blank Values",
            Width = global::OfficeIMO.OfficeLength.Points(320D),
            Height = global::OfficeIMO.OfficeLength.Points(190D),
            Layout = layout
        });

        Assert.DoesNotContain(lineDrawing.Shapes, shape =>
            shape.Shape.Kind == OfficeShapeKind.Line &&
            shape.Shape.StrokeColor == seriesColor &&
            shape.Shape.StrokeWidth == 1.75D);
        Assert.Equal(2, lineDrawing.Shapes.Count(shape =>
            shape.Shape.Kind == OfficeShapeKind.Ellipse &&
            shape.Shape.FillColor == seriesColor &&
            shape.Shape.Width == 4D &&
            shape.Shape.Height == 4D));
        Assert.DoesNotContain(lineDrawing.Elements.OfType<OfficeDrawingText>(), text => text.Text.Contains("NaN", StringComparison.Ordinal));
    }

    [Fact]
    public void FlowDrawing_StripsBracketedColorDirectivesFromNumberFormats() {
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.ColumnClustered, new OfficeChartData(
                new[] { "Q1" },
                new[] { new OfficeSeries("Actual", new[] { -1234D }) })) {
            Name = "Signed label chart",
            Title = "Signed Labels",
            Width = global::OfficeIMO.OfficeLength.Points(260D),
            Height = global::OfficeIMO.OfficeLength.Points(160D),
            Layout = new OfficeChartLayout() {
                ShowDataLabels = true,
                ShowDataLabelValues = true,
                DataLabelNumberFormat = "#,##0;[Red]-#,##0"
            }
        });

        var labels = drawing.Elements.OfType<OfficeDrawingText>().Select(text => text.Text).ToList();

        Assert.Contains("-1,234", labels);
        Assert.DoesNotContain(labels, label => label.Contains("[Red]", StringComparison.Ordinal));
    }

    [Fact]
    public void FlowDrawing_FormatsPercentStackedAxesAsPercentagesByDefault() {
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.ColumnStacked100, new OfficeChartData(
                new[] { "Q1" },
                new[] {
                    new OfficeSeries("Passed", new[] { 8D }),
                    new OfficeSeries("Failed", new[] { 2D })
                })) {
            Name = "Percent stacked chart",
            Title = "Percent Axis",
            Width = global::OfficeIMO.OfficeLength.Points(260D),
            Height = global::OfficeIMO.OfficeLength.Points(160D)
        });

        var labels = drawing.Elements.OfType<OfficeDrawingText>().Select(text => text.Text).ToList();

        Assert.Contains("100%", labels);
        Assert.Contains("0%", labels);
        Assert.DoesNotContain("1", labels);
    }

    [Fact]
    public void FlowDrawing_UsesPerSeriesScatterXValuesForCategoryLabels() {
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.Scatter, new OfficeChartData(
                new[] { "1", "2" },
                new[] {
                    new OfficeSeries("First", new[] { 4D, 5D }) { XValues = new[] { 1D, 2D } },
                    new OfficeSeries("Second", new[] { 6D, 7D }) { XValues = new[] { 10D, 20D } }
                })) {
            Name = "Scatter labels",
            Title = "Scatter Labels",
            Width = global::OfficeIMO.OfficeLength.Points(320D),
            Height = global::OfficeIMO.OfficeLength.Points(190D),
            Layout = new OfficeChartLayout() {
                ShowDataLabels = true,
                ShowDataLabelValues = true,
                ShowDataLabelCategoryNames = true
            }
        });

        var labels = drawing.Elements.OfType<OfficeDrawingText>().Select(text => text.Text).ToList();

        Assert.Contains("10; 6", labels);
        Assert.Contains("20; 7", labels);
        Assert.DoesNotContain("1; 6", labels);
    }

    [Fact]
    public void FlowDrawing_RendersRadarDataLabels() {
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.Radar, new OfficeChartData(
                new[] { "Security", "Reliability", "UX" },
                new[] { new OfficeSeries("Current", new[] { 7D, 6D, 5D }) })) {
            Name = "Radar labels",
            Title = "Radar Labels",
            Width = global::OfficeIMO.OfficeLength.Points(280D),
            Height = global::OfficeIMO.OfficeLength.Points(180D),
            Layout = new OfficeChartLayout() {
                ShowDataLabels = true,
                ShowDataLabelValues = true
            }
        });

        var labels = drawing.Elements.OfType<OfficeDrawingText>().Select(text => text.Text).ToList();

        Assert.Contains("7", labels);
        Assert.Contains("6", labels);
        Assert.Contains("5", labels);
    }

    [Fact]
    public void FlowDrawing_UsesNegativeNumberFormatSectionForDataLabels() {
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.ColumnClustered, new OfficeChartData(
                new[] { "Q1" },
                new[] { new OfficeSeries("Actual", new[] { -10D }) })) {
            Name = "Negative labels",
            Title = "Negative Labels",
            Width = global::OfficeIMO.OfficeLength.Points(260D),
            Height = global::OfficeIMO.OfficeLength.Points(160D),
            Layout = new OfficeChartLayout() {
                ShowDataLabels = true,
                ShowDataLabelValues = true,
                DataLabelNumberFormat = "#,##0;(#,##0)"
            }
        });

        Assert.Contains(drawing.Elements.OfType<OfficeDrawingText>(), text => text.Text == "(10)");
    }

    [Fact]
    public void FlowDrawing_PreservesLiteralAffixesInNumberFormatSections() {
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.ColumnClustered, new OfficeChartData(
                new[] { "Q1", "Q2", "Q3" },
                new[] { new OfficeSeries("Actual", new[] { 1234D, -25D, 0D }) })) {
            Name = "Affix labels",
            Title = "Affix Labels",
            Width = global::OfficeIMO.OfficeLength.Points(280D),
            Height = global::OfficeIMO.OfficeLength.Points(180D),
            Layout = new OfficeChartLayout() {
                ShowDataLabels = true,
                ShowDataLabelValues = true,
                DataLabelNumberFormat = "$#,##0.00;($#,##0.00);0 \"kg\""
            }
        });

        List<string> labels = drawing.Elements.OfType<OfficeDrawingText>().Select(text => text.Text).ToList();

        Assert.Contains("$1,234.00", labels);
        Assert.Contains("($25.00)", labels);
        Assert.Contains("0 kg", labels);
    }

    [Fact]
    public void FlowDrawing_PreservesOptionalDecimalPlaceholdersInNumberFormats() {
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.ColumnClustered, new OfficeChartData(
                new[] { "Q1", "Q2", "Q3" },
                new[] { new OfficeSeries("Actual", new[] { 1.2D, 1.25D, 1D }) })) {
            Name = "Optional decimal labels",
            Title = "Optional Decimal Labels",
            Width = global::OfficeIMO.OfficeLength.Points(280D),
            Height = global::OfficeIMO.OfficeLength.Points(180D),
            Layout = new OfficeChartLayout() {
                ShowDataLabels = true,
                ShowDataLabelValues = true,
                DataLabelNumberFormat = "#,##0.##"
            }
        });

        List<string> labels = drawing.Elements.OfType<OfficeDrawingText>().Select(text => text.Text).ToList();

        Assert.Contains("1.2", labels);
        Assert.Contains("1.25", labels);
        Assert.Contains("1", labels);
        Assert.DoesNotContain("1.20", labels);
        Assert.DoesNotContain("1.00", labels);
    }

    [Fact]
    public void FlowDrawing_SuppressesMarkersForIndividualSeries() {
        OfficeColor hiddenColor = OfficeColor.Parse("#C1121F");
        OfficeColor visibleColor = OfficeColor.Parse("#0077B6");
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.Line, new OfficeChartData(
                new[] { "Q1", "Q2", "Q3" },
                new[] {
                    new OfficeSeries("Hidden", new[] { 10D, 20D, 14D }) { Color = hiddenColor, ShowMarkers = false },
                    new OfficeSeries("Visible", new[] { 12D, 18D, 16D }) { Color = visibleColor, ShowMarkers = true }
                })) {
            Name = "Line marker visibility",
            Title = "Line Markers",
            Width = global::OfficeIMO.OfficeLength.Points(260D),
            Height = global::OfficeIMO.OfficeLength.Points(160D),
            Layout = new OfficeChartLayout() { ShowMarkers = true }
        });

        Assert.DoesNotContain(drawing.Shapes, shape =>
            shape.Shape.Kind == OfficeShapeKind.Ellipse &&
            shape.Shape.FillColor == hiddenColor);
        Assert.Contains(drawing.Shapes, shape =>
            shape.Shape.Kind == OfficeShapeKind.Ellipse &&
            shape.Shape.FillColor == visibleColor);
    }

    [Fact]
    public void FlowDrawing_CanSuppressChartBackgroundFill() {
        var style = new OfficeChartStyle() { ShowBackground = false };

        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.ColumnClustered, new OfficeChartData(
                new[] { "Q1" },
                new[] {
                    new OfficeSeries("Actual", new[] { 12D })
                })) {
            Name = "Transparent chart",
            Width = global::OfficeIMO.OfficeLength.Points(180D),
            Height = global::OfficeIMO.OfficeLength.Points(120D),
            Style = style
        });

        OfficeDrawingShape background = drawing.Shapes[0];
        Assert.Equal(OfficeShapeKind.Rectangle, background.Shape.Kind);
        Assert.Null(background.Shape.FillColor);
    }

    [Fact]
    public void FlowDrawing_CanSuppressChartBorder() {
        var style = new OfficeChartStyle() { ShowBorder = false };

        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.ColumnClustered, new OfficeChartData(
                new[] { "Q1" },
                new[] {
                    new OfficeSeries("Actual", new[] { 12D })
                })) {
            Name = "Borderless chart",
            Width = global::OfficeIMO.OfficeLength.Points(180D),
            Height = global::OfficeIMO.OfficeLength.Points(120D),
            Style = style
        });

        OfficeDrawingShape background = drawing.Shapes[0];
        Assert.Equal(OfficeShapeKind.Rectangle, background.Shape.Kind);
        Assert.Null(background.Shape.StrokeColor);
        Assert.Equal(0D, background.Shape.StrokeWidth);
    }

    [Fact]
    public void FlowDrawing_PointScopedDataLabelsDoNotPromoteToEveryPoint() {
        var layout = new OfficeChartLayout() {
            ShowLegend = false,
            ShowDataLabels = true,
            ShowDataLabelCategoryNames = true,
            DataLabelPointIndexes = new Dictionary<int, IReadOnlyCollection<int>> {
                [0] = new[] { 1 }
            }
        };

        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.Pie, new OfficeChartData(
                new[] { "HiddenLabel", "VisibleLabel" },
                new[] {
                    new OfficeSeries("Actual", new[] { 1D, 2D })
                })) {
            Name = "Scoped labels",
            Width = global::OfficeIMO.OfficeLength.Points(220D),
            Height = global::OfficeIMO.OfficeLength.Points(150D),
            Layout = layout
        });

        string text = string.Join(" ", drawing.Elements.OfType<OfficeDrawingText>().Select(item => item.Text));
        Assert.DoesNotContain("HiddenLabel", text);
        Assert.Contains("VisibleLabel", text);
    }

    [Fact]
    public void WordChartStyle_PreservesExplicitNoFillChartBackground() {
        var chart = new Chart(new ChartShapeProperties(new A.NoFill()));
        var chartElement = new BarChart(
            new BarDirection { Val = BarDirectionValues.Column },
            new BarGrouping { Val = BarGroupingValues.Clustered },
            CreateBarSeries(0U, new[] { "Q1" }, new[] { 1D }));
        var plotArea = new PlotArea(chartElement);

        OfficeChartStyle style = CreateNativeWordChartStyle(chart, chartElement, plotArea, OfficeChartType.ColumnClustered, 1, 1);

        Assert.False(style.ShowBackground);
    }

    [Fact]
    public void WordChartStyle_Uses_Word_Default_Chart_Surface_When_Style_Is_Implicit() {
        var chart = new Chart();
        var chartElement = new BarChart(
            new BarDirection { Val = BarDirectionValues.Column },
            new BarGrouping { Val = BarGroupingValues.Clustered },
            CreateBarSeries(0U, new[] { "Q1" }, new[] { 1D }));
        var plotArea = new PlotArea(chartElement);

        OfficeChartStyle style = CreateNativeWordChartStyle(chart, chartElement, plotArea, OfficeChartType.ColumnClustered, 1, 1);

        Assert.True(style.ShowBackground);
        Assert.True(style.ShowBorder);
        Assert.Equal(OfficeColor.White, style.BackgroundColor);
        Assert.Equal(OfficeColor.Black, style.TitleColor);
        Assert.Equal("Calibri", style.FontFamily);
    }

    [Fact]
    public void WordChartStyle_PreservesExplicitNoLineChartBorder() {
        var chart = new Chart(new ChartShapeProperties(new A.Outline(new A.NoFill())));
        var chartElement = new BarChart(
            new BarDirection { Val = BarDirectionValues.Column },
            new BarGrouping { Val = BarGroupingValues.Clustered },
            CreateBarSeries(0U, new[] { "Q1" }, new[] { 1D }));
        var plotArea = new PlotArea(chartElement);

        OfficeChartStyle style = CreateNativeWordChartStyle(chart, chartElement, plotArea, OfficeChartType.ColumnClustered, 1, 1);

        Assert.False(style.ShowBorder);
    }

    [Fact]
    public void WordChartStyle_PreservesDisabledPieSliceColorVariation() {
        var chart = new Chart();
        var chartElement = new PieChart(
            new VaryColors { Val = false },
            CreatePieSeries(0U, new[] { "A", "B", "C" }, new[] { 1D, 2D, 3D }));
        var plotArea = new PlotArea(chartElement);

        OfficeChartStyle style = CreateNativeWordChartStyle(chart, chartElement, plotArea, OfficeChartType.Pie, 3, 1);

        Assert.Equal(style.SeriesPalette[0], style.SeriesPalette[1]);
        Assert.Equal(style.SeriesPalette[0], style.SeriesPalette[2]);
    }

    [Fact]
    public void WordChartStyle_KeepsPaletteAlignedAfterSkippedSeries() {
        OfficeColor skippedColor = OfficeColor.Parse("#C1121F");
        OfficeColor visibleColor = OfficeColor.Parse("#0077B6");
        var skippedSeries = new BarChartSeries(
            new DocumentFormat.OpenXml.Drawing.Charts.Index { Val = 0U },
            new Order { Val = 0U },
            new SeriesText(new NumericValue("Skipped")),
            new ChartShapeProperties(new A.SolidFill(new A.RgbColorModelHex { Val = "C1121F" })));
        BarChartSeries visibleSeries = CreateBarSeries(1U, new[] { "Q1" }, new[] { 4D });
        visibleSeries.Append(new ChartShapeProperties(new A.SolidFill(new A.RgbColorModelHex { Val = "0077B6" })));
        var chart = new Chart();
        var chartElement = new BarChart(
            new BarDirection { Val = BarDirectionValues.Column },
            new BarGrouping { Val = BarGroupingValues.Clustered },
            skippedSeries,
            visibleSeries);
        var plotArea = new PlotArea(chartElement);

        OfficeChartStyle style = CreateNativeWordChartStyle(chart, chartElement, plotArea, OfficeChartType.ColumnClustered, 1, 1);

        Assert.NotEqual(skippedColor, style.SeriesPalette[0]);
        Assert.Equal(visibleColor, style.SeriesPalette[0]);
    }

    [Fact]
    public void WordChartSeriesExtraction_PreservesDoughnutSeriesFills() {
        OfficeColor outerColor = OfficeColor.Parse("#C1121F");
        OfficeColor innerColor = OfficeColor.Parse("#0077B6");
        PieChartSeries outerSeries = CreatePieSeries(0U, new[] { "Passed", "Failed" }, new[] { 4D, 1D });
        outerSeries.Append(new ChartShapeProperties(new A.SolidFill(new A.RgbColorModelHex { Val = "C1121F" })));
        PieChartSeries innerSeries = CreatePieSeries(1U, new[] { "Passed", "Failed" }, new[] { 3D, 2D });
        innerSeries.Append(new ChartShapeProperties(new A.SolidFill(new A.RgbColorModelHex { Val = "0077B6" })));
        var doughnutChart = new DoughnutChart(
            new VaryColors { Val = false },
            outerSeries,
            innerSeries);

        IReadOnlyList<OfficeSeries> series = ExtractNativeWordChartSeries(new Chart(), doughnutChart, OfficeChartType.Doughnut);

        Assert.Equal(2, series.Count);
        Assert.Equal(outerColor, series[0].Color);
        Assert.Equal(innerColor, series[1].Color);
    }

    private static IReadOnlyList<OfficeSeries> ExtractNativeWordChartSeries(Chart chart, OpenXmlElement chartElement, OfficeChartType chartKind) =>
        ExtractNativeWordChartSeries(chart, chartElement, chartKind, out _);

    private static IReadOnlyList<OfficeSeries> ExtractNativeWordChartSeries(Chart chart, OpenXmlElement chartElement, OfficeChartType chartKind,
        out IReadOnlyList<string> categories) {
        MethodInfo method = typeof(WordPdfConverterExtensions).GetMethod("ExtractNativeWordChartSeries", BindingFlags.NonPublic | BindingFlags.Static)!;
        object?[] arguments = { Node(chart), Node(chartElement), chartKind, new Dictionary<string, OfficeColor>(), NoNode, null };
        try {
            var series = (IReadOnlyList<OfficeSeries>)method.Invoke(null, arguments)!;
            categories = (IReadOnlyList<string>)arguments[5]!;
            return series;
        } catch (TargetInvocationException exception) when (exception.InnerException != null) {
            System.Runtime.ExceptionServices.ExceptionDispatchInfo.Capture(exception.InnerException).Throw();
            throw;
        }
    }

    // The converter reads elements through OfficeIMO.Word's internal node handle; several referenced assemblies compile
    // a type of that name, so the tests reach it by reflection.
    private static readonly Type NodeType = typeof(OfficeIMO.Word.WordDocument).Assembly.GetType("OfficeIMO.OpenXml.Internal.OfficeXmlNode", throwOnError: true)!;
    private static readonly object NoNode = Activator.CreateInstance(NodeType)!;

    private static object Node(OpenXmlElement element) => WordNodeXml.NodeInTree(element);

    private static OfficeChartStyle CreateNativeWordChartStyle(Chart chart, OpenXmlElement chartElement, PlotArea plotArea, OfficeChartType chartKind, int categoryCount, int seriesCount) {
        MethodInfo method = typeof(WordPdfConverterExtensions).GetMethod("CreateNativeWordChartStyle", BindingFlags.NonPublic | BindingFlags.Static)!;
        return (OfficeChartStyle)method.Invoke(null, new object[] {
            Node(chart),
            Node(chartElement),
            Node(plotArea),
            chartKind,
            categoryCount,
            seriesCount,
            new Dictionary<string, OfficeColor>(),
            NoNode
        })!;
    }

    private static double GetLongestAxisLineWidth(OfficeDrawing drawing) {
        return drawing.Shapes
            .Where(shape => shape.Shape.Kind == OfficeShapeKind.Line &&
                            shape.Shape.StrokeWidth == 0.75D &&
                            shape.Shape.Width > 20D)
            .Select(shape => shape.Shape.Width)
            .DefaultIfEmpty(0D)
            .Max();
    }

    private static BarChartSeries CreateBarSeries(uint index, string[] categories, double[] values, DataLabels? dataLabels = null) {
        var series = new BarChartSeries(
            new DocumentFormat.OpenXml.Drawing.Charts.Index { Val = index },
            new Order { Val = index },
            new SeriesText(new NumericValue("Series " + (index + 1))),
            CreateCategoryAxisData(categories),
            CreateValues(values));
        if (dataLabels != null) {
            series.Append(dataLabels);
        }

        return series;
    }

    private static PieChartSeries CreatePieSeries(uint index, string[] categories, double[] values) {
        return new PieChartSeries(
            new DocumentFormat.OpenXml.Drawing.Charts.Index { Val = index },
            new Order { Val = index },
            new SeriesText(new NumericValue("Series " + (index + 1))),
            CreateCategoryAxisData(categories),
            CreateValues(values));
    }

    private static LineChartSeries CreateLineSeries(uint index, string[] categories, double[] values) {
        return new LineChartSeries(
            new DocumentFormat.OpenXml.Drawing.Charts.Index { Val = index },
            new Order { Val = index },
            new SeriesText(new NumericValue("Series " + (index + 1))),
            CreateCategoryAxisData(categories),
            CreateValues(values));
    }

    private static CategoryAxisData CreateCategoryAxisData(string[] categories) {
        var cache = new StringCache(new PointCount { Val = (uint)categories.Length });
        for (uint index = 0; index < categories.Length; index++) {
            cache.Append(new StringPoint(new NumericValue(categories[index])) { Index = index });
        }

        return new CategoryAxisData(new StringReference(cache));
    }

    private static Values CreateValues(double[] values) {
        var cache = new NumberingCache(new PointCount { Val = (uint)values.Length });
        for (uint index = 0; index < values.Length; index++) {
            cache.Append(new NumericPoint(new NumericValue(values[index].ToString("0.####", System.Globalization.CultureInfo.InvariantCulture))) { Index = index });
        }

        return new Values(new NumberReference(cache));
    }

    [Fact]
    public void FlowDrawing_SkipsNonFiniteScatterXCoordinates() {
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.Scatter, new OfficeChartData(
                new[] { "1", "2", "3" },
                new[] {
                    new OfficeSeries("Actual", new[] { 3D, 4D, 5D }) { XValues = new[] { 1D, double.NaN, 3D } }
                })) {
            Name = "Scatter",
            Title = "Finite Points",
            Width = global::OfficeIMO.OfficeLength.Points(320D),
            Height = global::OfficeIMO.OfficeLength.Points(190D)
        });

        int markerCount = drawing.Shapes.Count(shape =>
            shape.Shape.Kind == OfficeShapeKind.Ellipse &&
            shape.Shape.Width == 5D &&
            shape.Shape.Height == 5D);
        Assert.Equal(2, markerCount);
    }

    [Fact]
    public void FlowDrawing_RendersScatterPointColorsUsingSourcePointIndex() {
        OfficeColor highlight = OfficeColor.Parse("#2FB344");
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.Scatter, new OfficeChartData(
                new[] { "1", "2", "3" },
                new[] {
                    new OfficeSeries("Actual", new[] { 3D, 4D, 5D }) {
                        XValues = new[] { 1D, double.NaN, 3D },
                        Color = OfficeColor.Parse("#2563EB"),
                        PointColors = new OfficeColor?[] { null, highlight, OfficeColor.Parse("#F76707") }
                    }
                })) {
            Name = "Scatter point colors",
            Title = "Scatter Points",
            Width = global::OfficeIMO.OfficeLength.Points(320D),
            Height = global::OfficeIMO.OfficeLength.Points(190D)
        });

        Assert.DoesNotContain(drawing.Shapes, shape =>
            shape.Shape.Kind == OfficeShapeKind.Ellipse &&
            shape.Shape.Width == 5D &&
            shape.Shape.Height == 5D &&
            shape.Shape.FillColor == highlight);
        Assert.Contains(drawing.Shapes, shape =>
            shape.Shape.Kind == OfficeShapeKind.Ellipse &&
            shape.Shape.Width == 5D &&
            shape.Shape.Height == 5D &&
            shape.Shape.FillColor == OfficeColor.Parse("#F76707"));
    }

    [Fact]
    public void FlowDrawing_UsesSharedChartLayoutForDenseLabelsAndLegend() {
        string[] categories = Enumerable.Range(1, 12).Select(index => "M" + index.ToString("00", System.Globalization.CultureInfo.InvariantCulture)).ToArray();
        OfficeSeries[] series = Enumerable.Range(1, 6)
            .Select(index => new OfficeSeries(
                "Series " + index.ToString(System.Globalization.CultureInfo.InvariantCulture),
                categories.Select((_, category) => 8D + index * 2D + category).ToArray()))
            .ToArray();
        var layout = new OfficeChartLayout() {
            SeriesLegendWidthRatio = 0.42D,
            LegendRowHeight = OfficeLength.Points(14D),
            LegendSwatchSize = OfficeLength.Points(8D),
            LegendTextGap = OfficeLength.Points(5D),
            LegendFontSize = OfficeLength.Points(8.5D),
            AxisLabelFontSize = OfficeLength.Points(7.5D),
            CategoryAxisLabelWidth = OfficeLength.Points(44D),
            MaxCategoryAxisLabels = 3
        };

        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.Line, new OfficeChartData(categories, series)) {
            Name = "Dense chart",
            Title = "Dense Layout",
            Width = global::OfficeIMO.OfficeLength.Points(360D),
            Height = global::OfficeIMO.OfficeLength.Points(210D),
            Layout = layout
        });

        var textBoxes = drawing.Elements.OfType<OfficeDrawingText>().ToList();
        var categoryLabels = textBoxes.Where(item => categories.Contains(item.Text)).OrderBy(item => item.X).ToList();
        var legendLabels = textBoxes.Where(item => item.Text.StartsWith("Series ", System.StringComparison.Ordinal)).OrderBy(item => item.Y).ToList();

        Assert.Equal(3, categoryLabels.Count);
        Assert.All(categoryLabels, item => Assert.Equal(7.5D, item.Font.Size, 3));
        Assert.Equal(6, legendLabels.Count);
        Assert.All(legendLabels, item => Assert.Equal(8.5D, item.Font.Size, 3));
        OfficeDrawingQualityReport report = OfficeDrawingQualityAnalyzer.Analyze(drawing);
        Assert.False(report.HasIssues, string.Join("; ", report.Issues.Select(issue => issue.ToString())));

        byte[] bytes = PdfDocument.Create(new PdfCreateOptions {
                PageSetup = {
                    Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(460), global::OfficeIMO.OfficeLength.Points(310)),
                    Margins = { Left = global::OfficeIMO.OfficeLength.Points(36), Right = global::OfficeIMO.OfficeLength.Points(36), Top = global::OfficeIMO.OfficeLength.Points(36), Bottom = global::OfficeIMO.OfficeLength.Points(36) }
                },
                CompressContentStreams = false
            })
            .Drawing(drawing, OfficeAlignment.Left)
            .ToBytes();

        using var pdf = PdfPigDocument.Open(new MemoryStream(bytes));
        string text = string.Join("", pdf.GetPage(1).Letters.Select(letter => letter.Value));

        Assert.Contains("Dense Layout", text, System.StringComparison.Ordinal);
        Assert.Contains("Series 1", text, System.StringComparison.Ordinal);
        Assert.Contains("Series 6", text, System.StringComparison.Ordinal);
        Assert.Contains("M01", text, System.StringComparison.Ordinal);
        Assert.DoesNotContain("M02", text, System.StringComparison.Ordinal);
    }

    [Fact]
    public void FlowDrawing_PreventsDenseCategoryLabelOverlapByDefault() {
        string[] categories = Enumerable.Range(1, 12).Select(index => "M" + index.ToString("00", System.Globalization.CultureInfo.InvariantCulture)).ToArray();
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.Line, new OfficeChartData(
                categories,
                new[] {
                    new OfficeSeries("Actual", categories.Select((_, index) => 10D + index).ToArray())
                })) {
            Name = "Dense chart",
            Title = "Dense Labels",
            Width = global::OfficeIMO.OfficeLength.Points(300D),
            Height = global::OfficeIMO.OfficeLength.Points(180D),
            Layout = new OfficeChartLayout() { MaxCategoryAxisLabels = 12 }
        });

        var categoryLabels = drawing.Elements
            .OfType<OfficeDrawingText>()
            .Where(item => categories.Contains(item.Text))
            .ToList();
        OfficeDrawingQualityReport report = OfficeDrawingQualityAnalyzer.Analyze(drawing);

        Assert.True(categoryLabels.Count < categories.Length);
        Assert.False(report.HasIssues, string.Join("; ", report.Issues.Select(issue => issue.ToString())));
    }

    [Fact]
    public void FlowDrawing_StrictDenseCategoryLabelsCanSurfaceQualityIssues() {
        string[] categories = Enumerable.Range(1, 12).Select(index => "M" + index.ToString("00", System.Globalization.CultureInfo.InvariantCulture)).ToArray();
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.Line, new OfficeChartData(
                categories,
                new[] {
                    new OfficeSeries("Actual", categories.Select((_, index) => 10D + index).ToArray())
                })) {
            Name = "Strict dense chart",
            Title = "Strict Labels",
            Width = global::OfficeIMO.OfficeLength.Points(300D),
            Height = global::OfficeIMO.OfficeLength.Points(180D),
            Layout = new OfficeChartLayout() { MaxCategoryAxisLabels = 12, PreventLabelOverlap = false }
        });

        Assert.Contains(OfficeDrawingQualityAnalyzer.Analyze(drawing).Issues, issue => issue.Kind == OfficeDrawingQualityIssueKind.TextOverlap);
    }

    [Fact]
    public void FlowDrawing_RendersSharedStyledChartPaletteAndTextColors() {
        var style = new OfficeChartStyle() {
            SeriesPalette = new[] {
                OfficeColor.FromRgb(18, 52, 86),
                OfficeColor.FromRgb(120, 40, 160)
            },
            FontFamily = "Aptos",
            BackgroundColor = OfficeColor.FromRgb(242, 248, 255),
            BorderColor = OfficeColor.FromRgb(12, 34, 56),
            AxisColor = OfficeColor.FromRgb(64, 70, 80),
            GridlineColor = OfficeColor.FromRgb(210, 220, 235),
            TextColor = OfficeColor.FromRgb(20, 30, 45),
            MutedTextColor = OfficeColor.FromRgb(90, 105, 125),
            AxisTitleColor = OfficeColor.FromRgb(220, 38, 38),
            TitleColor = OfficeColor.FromRgb(200, 10, 10),
            TitleFontFamily = "Aptos Display",
            TitleFontSize = OfficeLength.Points(15D),
            TitleFontStyle = OfficeFontStyle.Bold | OfficeFontStyle.Italic,
            LegendTextColor = OfficeColor.FromRgb(15, 118, 110),
            DataLabelTextColor = OfficeColor.FromRgb(234, 88, 12)
        };
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.ColumnClustered, new OfficeChartData(
                new[] { "Q1", "Q2", "Q3" },
                new[] {
                    new OfficeSeries("Actual", new[] { 12D, 18D, 24D }),
                    new OfficeSeries("Target", new[] { 10D, 20D, 26D })
                })) {
            Name = "Styled chart",
            Title = "Styled Revenue",
            Width = global::OfficeIMO.OfficeLength.Points(320D),
            Height = global::OfficeIMO.OfficeLength.Points(190D),
            Style = style,
            Layout = new OfficeChartLayout() {
                LegendFontFamily = "Aptos Legend",
                AxisTextFontFamily = "Aptos Axis Label",
                ShowDataLabels = true,
                ShowDataLabelValues = true,
                DataLabelFontFamily = "Aptos Data",
                CategoryAxisTitle = "Quarter",
                LegendFontStyle = OfficeFontStyle.Bold,
                AxisTextFontStyle = OfficeFontStyle.Italic,
                DataLabelFontStyle = OfficeFontStyle.Italic,
                AxisTitleFontSize = OfficeLength.Points(10.5D),
                AxisTitleFontFamily = "Aptos Axis Title",
                AxisTitleFontStyle = OfficeFontStyle.Bold
            }
        });

        OfficeDrawingText title = Assert.Single(drawing.Elements.OfType<OfficeDrawingText>(), item => item.Text == "Styled Revenue");
        Assert.Equal("Aptos Display", title.Font.FamilyName);
        Assert.Equal(15D, title.Font.Size, 3);
        Assert.True(title.Font.IsBold);
        Assert.True(title.Font.IsItalic);
        OfficeDrawingText legend = Assert.Single(drawing.Elements.OfType<OfficeDrawingText>(), item => item.Text == "Actual");
        OfficeDrawingText dataLabel = Assert.Single(drawing.Elements.OfType<OfficeDrawingText>(), item => item.Text == "12");
        OfficeDrawingText axisLabel = Assert.Single(drawing.Elements.OfType<OfficeDrawingText>(), item => item.Text == "Q1");
        OfficeDrawingText axisTitle = Assert.Single(drawing.Elements.OfType<OfficeDrawingText>(), item => item.Text == "Quarter");
        Assert.Equal("Aptos Legend", legend.Font.FamilyName);
        Assert.Equal("Aptos Data", dataLabel.Font.FamilyName);
        Assert.Equal("Aptos Axis Label", axisLabel.Font.FamilyName);
        Assert.Equal("Aptos Axis Title", axisTitle.Font.FamilyName);
        Assert.Equal(10.5D, axisTitle.Font.Size, 3);
        Assert.Equal(OfficeColor.FromRgb(15, 118, 110), legend.Color);
        Assert.Equal(OfficeColor.FromRgb(234, 88, 12), dataLabel.Color);
        Assert.Equal(OfficeColor.FromRgb(90, 105, 125), axisLabel.Color);
        Assert.Equal(OfficeColor.FromRgb(220, 38, 38), axisTitle.Color);
        Assert.True(legend.Font.IsBold);
        Assert.True(dataLabel.Font.IsItalic);
        Assert.True(axisLabel.Font.IsItalic);
        Assert.True(axisTitle.Font.IsBold);
        Assert.False(axisTitle.Font.IsItalic);

        byte[] bytes = PdfDocument.Create(new PdfCreateOptions {
                PageSetup = {
                    Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(420), global::OfficeIMO.OfficeLength.Points(280)),
                    Margins = { Left = global::OfficeIMO.OfficeLength.Points(36), Right = global::OfficeIMO.OfficeLength.Points(36), Top = global::OfficeIMO.OfficeLength.Points(36), Bottom = global::OfficeIMO.OfficeLength.Points(36) }
                },
                CompressContentStreams = false
            })
            .Drawing(drawing, OfficeAlignment.Left)
            .ToBytes();

        string raw = Encoding.ASCII.GetString(bytes);
        Assert.Contains("0.949 0.973 1 rg", raw, System.StringComparison.Ordinal);
        Assert.Contains("0.071 0.204 0.337 rg", raw, System.StringComparison.Ordinal);
        Assert.Contains("0.471 0.157 0.627 rg", raw, System.StringComparison.Ordinal);
        Assert.Contains("0.784 0.039 0.039 rg", raw, System.StringComparison.Ordinal);

        using var pdf = PdfPigDocument.Open(new MemoryStream(bytes));
        string text = string.Join("", pdf.GetPage(1).Letters.Select(letter => letter.Value));

        Assert.Contains("Styled Revenue", text, System.StringComparison.Ordinal);
        Assert.Contains("Actual", text, System.StringComparison.Ordinal);
        Assert.Contains("Target", text, System.StringComparison.Ordinal);
        Assert.Contains("Q1", text, System.StringComparison.Ordinal);
    }

    [Fact]
    public void FlowDrawing_PlacesSeriesLegendAtBottomWhenRequested() {
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.ColumnClustered, new OfficeChartData(
                new[] { "Q1", "Q2", "Q3" },
                new[] {
                    new OfficeSeries("Actual", new[] { 12D, 18D, 24D }),
                    new OfficeSeries("Target", new[] { 10D, 20D, 26D })
                })) {
            Name = "Bottom legend chart",
            Title = "Bottom Legend",
            Width = global::OfficeIMO.OfficeLength.Points(320D),
            Height = global::OfficeIMO.OfficeLength.Points(190D),
            Layout = new OfficeChartLayout() { LegendPosition = OfficeChartLegendPosition.Bottom }
        });

        OfficeDrawingText actual = drawing.Elements.OfType<OfficeDrawingText>().Single(text => text.Text == "Actual");
        OfficeDrawingText target = drawing.Elements.OfType<OfficeDrawingText>().Single(text => text.Text == "Target");

        Assert.True(actual.Y > 160D, "Expected bottom legend text to be placed below the plot area.");
        Assert.True(target.Y > 160D, "Expected bottom legend text to be placed below the plot area.");
        Assert.True(actual.X < 180D, "Expected bottom legend text to use a horizontal band instead of the right-side legend strip.");
        Assert.True(target.X < 260D, "Expected bottom legend text to use a horizontal band instead of the right-side legend strip.");
    }

    [Fact]
    public void FlowDrawing_UsesSeriesColorsForTopBottomLegendBands() {
        OfficeColor actualColor = OfficeColor.Parse("#C1121F");
        OfficeColor targetColor = OfficeColor.Parse("#0077B6");
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.ColumnClustered, new OfficeChartData(
                new[] { "Q1", "Q2", "Q3" },
                new[] {
                    new OfficeSeries("Actual", new[] { 12D, 18D, 24D }) { Color = actualColor },
                    new OfficeSeries("Target", new[] { 10D, 20D, 26D }) { Color = targetColor }
                })) {
            Name = "Bottom legend color chart",
            Title = "Bottom Legend Colors",
            Width = global::OfficeIMO.OfficeLength.Points(320D),
            Height = global::OfficeIMO.OfficeLength.Points(190D),
            Layout = new OfficeChartLayout() { LegendPosition = OfficeChartLegendPosition.Bottom }
        });

        Assert.Contains(drawing.Shapes, shape =>
            shape.Shape.Kind == OfficeShapeKind.Rectangle &&
            shape.Shape.Width == 6D &&
            shape.Shape.Height == 6D &&
            shape.Y > 160D &&
            shape.Shape.FillColor == actualColor);
        Assert.Contains(drawing.Shapes, shape =>
            shape.Shape.Kind == OfficeShapeKind.Rectangle &&
            shape.Shape.Width == 6D &&
            shape.Shape.Height == 6D &&
            shape.Y > 160D &&
            shape.Shape.FillColor == targetColor);
    }

    [Fact]
    public void FlowDrawing_PlacesSeriesLegendAtLeftWhenRequested() {
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.ColumnClustered, new OfficeChartData(
                new[] { "Q1", "Q2", "Q3" },
                new[] {
                    new OfficeSeries("Actual", new[] { 12D, 18D, 24D }),
                    new OfficeSeries("Target", new[] { 10D, 20D, 26D })
                })) {
            Name = "Left legend chart",
            Title = "Left Legend",
            Width = global::OfficeIMO.OfficeLength.Points(320D),
            Height = global::OfficeIMO.OfficeLength.Points(190D),
            Layout = new OfficeChartLayout() { LegendPosition = OfficeChartLegendPosition.Left }
        });

        OfficeDrawingText actual = drawing.Elements.OfType<OfficeDrawingText>().Single(text => text.Text == "Actual");
        OfficeDrawingText q1 = drawing.Elements.OfType<OfficeDrawingText>().Single(text => text.Text == "Q1");

        Assert.True(actual.X < 40D, "Expected left legend text to be placed in the left-side legend strip.");
        Assert.True(q1.X > actual.X + 60D, "Expected the plot area to move right when a left legend is present.");
    }

    [Fact]
    public void FlowDrawing_OverlayLegendDoesNotReservePlotSpace() {
        var data = new OfficeChartData(
            new[] { "Q1", "Q2", "Q3" },
            new[] {
                new OfficeSeries("Actual", new[] { 12D, 18D, 24D }),
                new OfficeSeries("Target", new[] { 10D, 20D, 26D })
            });
        OfficeDrawing reserved = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.Line, data) {
            Name = "Reserved legend chart",
            Title = "Reserved Legend",
            Width = global::OfficeIMO.OfficeLength.Points(320D),
            Height = global::OfficeIMO.OfficeLength.Points(190D),
            Layout = new OfficeChartLayout() { LegendPosition = OfficeChartLegendPosition.Right }
        });
        OfficeDrawing overlay = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.Line, data) {
            Name = "Overlay legend chart",
            Title = "Overlay Legend",
            Width = global::OfficeIMO.OfficeLength.Points(320D),
            Height = global::OfficeIMO.OfficeLength.Points(190D),
            Layout = new OfficeChartLayout() { LegendPosition = OfficeChartLegendPosition.Right, OverlayLegend = true }
        });

        double reservedAxisWidth = GetLongestAxisLineWidth(reserved);
        double overlayAxisWidth = GetLongestAxisLineWidth(overlay);

        Assert.True(overlayAxisWidth > reservedAxisWidth + 30D, "Expected overlaid legends to avoid shrinking the plot area.");
        Assert.Contains(overlay.Elements.OfType<OfficeDrawingText>(), text => text.Text == "Actual" && text.X < 320D);
    }

    [Fact]
    public void FlowDrawing_SuppressesHiddenAxesAndLegendEntries() {
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.ColumnClustered, new OfficeChartData(
                new[] { "Q1", "Q2" },
                new[] {
                    new OfficeSeries("HiddenLegend", new[] { 12D, 18D }) {
                        Color = OfficeColor.Parse("#4472c4"),
                        ShowMarkers = true,
                        ShowInLegend = false
                    },
                    new OfficeSeries("VisibleLegend", new[] { 10D, 16D }) { Color = OfficeColor.Parse("#70ad47") }
                })) {
            Name = "Hidden axes chart",
            Title = "Hidden Axes",
            Width = global::OfficeIMO.OfficeLength.Points(320D),
            Height = global::OfficeIMO.OfficeLength.Points(190D),
            Layout = new OfficeChartLayout() {
                ShowCategoryAxis = false,
                ShowValueAxis = false
            }
        });

        IReadOnlyList<string> labels = drawing.Elements.OfType<OfficeDrawingText>().Select(text => text.Text).ToArray();

        Assert.DoesNotContain("Q1", labels);
        Assert.DoesNotContain("Q2", labels);
        Assert.DoesNotContain("HiddenLegend", labels);
        Assert.Contains("VisibleLegend", labels);
        Assert.DoesNotContain(drawing.Shapes, shape =>
            shape.Shape.Kind == OfficeShapeKind.Line &&
            shape.Shape.StrokeWidth == 0.75D &&
            shape.Shape.StrokeColor == OfficeChartStyle.Default.AxisColor);
    }

    [Fact]
    public void FlowDrawing_RendersSharedHorizontalBarChartLabels() {
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.BarClustered, new OfficeChartData(
                new[] { "Low", "Medium", "High" },
                new[] {
                    new OfficeSeries("Current", new[] { 4D, 9D, 14D }),
                    new OfficeSeries("Target", new[] { 3D, 8D, 12D })
                })) {
            Name = "Risk bars",
            Title = "Risk Exposure",
            Width = global::OfficeIMO.OfficeLength.Points(320D),
            Height = global::OfficeIMO.OfficeLength.Points(190D)
        });

        var categoryLabels = drawing.Elements
            .OfType<OfficeDrawingText>()
            .Where(text => text.Text == "Low" || text.Text == "Medium" || text.Text == "High")
            .ToDictionary(text => text.Text);
        Assert.True(categoryLabels["High"].Y < categoryLabels["Medium"].Y && categoryLabels["Medium"].Y < categoryLabels["Low"].Y, "Expected horizontal bar chart categories to render in Word display order.");

        int verticalGridLines = drawing.Shapes.Count(shape =>
            shape.Shape.Kind == OfficeShapeKind.Line &&
            shape.Shape.StrokeWidth == 0.5D &&
            shape.Shape.Width <= 1D &&
            shape.Shape.Height > 20D);
        int horizontalGridLines = drawing.Shapes.Count(shape =>
            shape.Shape.Kind == OfficeShapeKind.Line &&
            shape.Shape.StrokeWidth == 0.5D &&
            shape.Shape.Width > 20D &&
            shape.Shape.Height <= 1D);
        Assert.Equal(3, verticalGridLines); // Ticks at 0, 5, 10 and 15: every one but the axis itself, as Office draws them.
        Assert.Equal(0, horizontalGridLines);

        byte[] bytes = PdfDocument.Create(new PdfCreateOptions {
                PageSetup = {
                    Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(420), global::OfficeIMO.OfficeLength.Points(280)),
                    Margins = { Left = global::OfficeIMO.OfficeLength.Points(36), Right = global::OfficeIMO.OfficeLength.Points(36), Top = global::OfficeIMO.OfficeLength.Points(36), Bottom = global::OfficeIMO.OfficeLength.Points(36) }
                },
                CompressContentStreams = false
            })
            .Drawing(drawing, OfficeAlignment.Left)
            .ToBytes();

        using var pdf = PdfPigDocument.Open(new MemoryStream(bytes));
        string text = string.Join("", pdf.GetPage(1).Letters.Select(letter => letter.Value));

        Assert.Contains("Risk Exposure", text, System.StringComparison.Ordinal);
        Assert.Contains("Current", text, System.StringComparison.Ordinal);
        Assert.Contains("Target", text, System.StringComparison.Ordinal);
        Assert.Contains("Low", text, System.StringComparison.Ordinal);
        Assert.Contains("Medium", text, System.StringComparison.Ordinal);
        Assert.Contains("High", text, System.StringComparison.Ordinal);
    }

    [Fact]
    public void FlowDrawing_RendersSharedRadarChartCategoryLabels() {
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.Radar, new OfficeChartData(
                new[] { "Security", "Reliability", "UX", "Speed", "Cost" },
                new[] {
                    new OfficeSeries("Current", new[] { 7D, 6D, 5D, 8D, 4D }),
                    new OfficeSeries("Target", new[] { 9D, 8D, 7D, 9D, 6D })
                })) {
            Name = "Capability radar",
            Title = "Capability Radar",
            Width = global::OfficeIMO.OfficeLength.Points(340D),
            Height = global::OfficeIMO.OfficeLength.Points(210D)
        });

        byte[] bytes = PdfDocument.Create(new PdfCreateOptions {
                PageSetup = {
                    Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(440), global::OfficeIMO.OfficeLength.Points(300)),
                    Margins = { Left = global::OfficeIMO.OfficeLength.Points(36), Right = global::OfficeIMO.OfficeLength.Points(36), Top = global::OfficeIMO.OfficeLength.Points(36), Bottom = global::OfficeIMO.OfficeLength.Points(36) }
                },
                CompressContentStreams = false
            })
            .Drawing(drawing, OfficeAlignment.Left)
            .ToBytes();

        using var pdf = PdfPigDocument.Open(new MemoryStream(bytes));
        string text = string.Join("", pdf.GetPage(1).Letters.Select(letter => letter.Value));

        Assert.Contains("Capability Radar", text, System.StringComparison.Ordinal);
        Assert.Contains("Current", text, System.StringComparison.Ordinal);
        Assert.Contains("Target", text, System.StringComparison.Ordinal);
        Assert.Contains("Security", text, System.StringComparison.Ordinal);
        Assert.Contains("Reliability", text, System.StringComparison.Ordinal);
        Assert.Contains("Speed", text, System.StringComparison.Ordinal);
    }

    [Fact]
    public void FlowDrawing_RendersRadarPointColorsOnMarkers() {
        OfficeColor highlight = OfficeColor.Parse("#F76707");
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.Radar, new OfficeChartData(
                new[] { "Security", "Reliability", "UX", "Speed" },
                new[] {
                    new OfficeSeries("Current", new[] { 7D, 6D, 5D, 8D }) {
                        Color = OfficeColor.Parse("#2563EB"),
                        PointColors = new OfficeColor?[] { null, null, highlight, null }
                    }
                })) {
            Name = "Radar point colors",
            Title = "Radar Points",
            Width = global::OfficeIMO.OfficeLength.Points(300D),
            Height = global::OfficeIMO.OfficeLength.Points(190D)
        });

        Assert.Contains(drawing.Shapes, shape =>
            shape.Shape.Kind == OfficeShapeKind.Ellipse &&
            shape.Shape.Width == 4D &&
            shape.Shape.Height == 4D &&
            shape.Shape.FillColor == highlight &&
            shape.Shape.StrokeColor == highlight);
    }

    private sealed class CountingReadOnlyCollection<T> : IReadOnlyCollection<T> {
        private readonly IReadOnlyList<T> _values;

        public CountingReadOnlyCollection(IReadOnlyList<T> values) {
            _values = values;
        }

        public int Count => _values.Count;

        public int EnumerationCount { get; private set; }

        public IEnumerator<T> GetEnumerator() {
            EnumerationCount++;
            return _values.GetEnumerator();
        }

        IEnumerator IEnumerable.GetEnumerator() => GetEnumerator();
    }
}
