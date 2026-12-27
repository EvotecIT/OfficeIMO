using DocumentFormat.OpenXml;
using OfficeIMO.Drawing;
using OfficeIMO.Word;
using Xunit;
using A = DocumentFormat.OpenXml.Drawing;
using C = DocumentFormat.OpenXml.Drawing.Charts;
using OfficeIMO.TestSupport.OpenXml;

namespace OfficeIMO.Tests;

public sealed class WordChartPresentationQualificationTests {
    [Fact]
    public void Snapshot_AcceptsEmptyTitleShapeProperties() {
        using var document = WordDocument.Create();
        var chart = Create(document, OfficeChartType.ColumnClustered);
        WordChartXml.Edit(document, chart, space => space.GetFirstChild<C.Chart>()!.Title!.AddChild(new C.ChartShapeProperties(), true));
        Assert.True(chart.TryGetOfficeSnapshot(out _));
    }

    [Fact]
    public void Snapshot_DrawsLegendOutlineWithALineJoin() {
        using var document = WordDocument.Create();
        var chart = Create(document, OfficeChartType.ColumnClustered);
        WordChartXml.Edit(document, chart, space => space.GetFirstChild<C.Chart>()!.Legend!.AddChild(
            new C.ChartShapeProperties(new A.Outline(new A.SolidFill(new A.RgbColorModelHex { Val = "445566" }), new A.Round())), true));
        Assert.True(chart.TryGetOfficeSnapshot(out var snapshot));
        Assert.Equal(OfficeColor.Parse("#445566"), snapshot.Style!.LegendBorderColor);
    }

    [Fact]
    public void Snapshot_RejectsMidpointCrossingInMixedAreaAndLinePlot() {
        using var document = WordDocument.Create();
        var chart = document.AddChart(OfficeChartType.Area,new OfficeChartData(new[] { "A", "B" }, new[] {
            new OfficeSeries("Area", new[] { 3d, 4d }),
            new OfficeSeries("Line", new[] { 5d, 6d }) {
                ShowMarkers = true,
                ChartType = OfficeChartType.Line,
                AxisGroup = OfficeChartAxisGroup.Secondary
            }
        }));
        WordChartXml.Edit(document, chart, space => space.Descendants<C.ValueAxis>().Last()
            .GetFirstChild<C.CrossBetween>()!.Val = C.CrossBetweenValues.MidpointCategory);
        Assert.False(chart.TryGetOfficeSnapshot(out _));
    }

    [Fact]
    public void Snapshot_RejectsDifferentCrossBetweenModesAcrossAreaAxes() {
        using var document = WordDocument.Create();
        var chart = document.AddChart(OfficeChartType.Area,new OfficeChartData(new[] { "A", "B" }, new[] {
            new OfficeSeries("Primary", new[] { 3d, 4d }),
            new OfficeSeries("Secondary", new[] { 5d, 6d }) {
                ShowMarkers = true,
                ChartType = OfficeChartType.Area,
                AxisGroup = OfficeChartAxisGroup.Secondary
            }
        }));
        var axes = WordChartXml.Read(chart).GetFirstChild<C.Chart>()!.PlotArea!.Elements<C.ValueAxis>().ToArray();
        Assert.Equal(2, axes.Length);
        WordChartXml.Edit(document, chart, space => space.GetFirstChild<C.Chart>()!.PlotArea!.Elements<C.ValueAxis>().ElementAt(1)
            .GetFirstChild<C.CrossBetween>()!.Val = C.CrossBetweenValues.MidpointCategory);
        string native = WordChartXml.Read(chart).OuterXml;
        Assert.False(chart.TryGetOfficeSnapshot(out _));
        Assert.Equal(native, WordChartXml.Read(chart).OuterXml);
        WordChartXml.Edit(document, chart, space => space.GetFirstChild<C.Chart>()!.PlotArea!.Elements<C.ValueAxis>().ElementAt(0)
            .GetFirstChild<C.CrossBetween>()!.Val = C.CrossBetweenValues.MidpointCategory);
        Assert.True(chart.TryGetOfficeSnapshot(out _));
    }

    [Theory]
    [InlineData("legend")]
    [InlineData("chart")]
    public void Snapshot_RejectsVisibleSurfaceOutlineWithUnresolvedColour(string surface) {
        using var document = WordDocument.Create();
        var chart = Create(document, OfficeChartType.ColumnClustered);
        WordChartXml.Edit(document, chart, space => {
            var native = space.GetFirstChild<C.Chart>()!;
            if (surface == "legend") native.Legend!.AddChild(
                new C.ChartShapeProperties(new A.Outline { Width = 25400 }), true);
            else space.AddChild(new C.ShapeProperties(new A.Outline { Width = 25400 }), true);
        });
        Assert.False(chart.TryGetOfficeSnapshot(out _));
    }

    [Theory]
    [InlineData(OfficeChartType.Line)]
    [InlineData(OfficeChartType.Area)]
    [InlineData(OfficeChartType.Scatter)]
    public void Snapshot_ClipsPointsOutsideExplicitValueBounds(OfficeChartType kind) {
        using var document = WordDocument.Create();
        var data = new OfficeChartData(new[] { "A", "B", "C" }, new[] {
            new OfficeSeries("Values", new[] { 0d, 10d, 20d }) {
                XValues = kind == OfficeChartType.Scatter ? new[] { 1d, 2d, 3d } : null
            } });
        var chart = document.AddChart(kind,data);
        WordChartXml.Edit(document, chart, space => {
            var plot = space.GetFirstChild<C.Chart>()!.PlotArea!;
            plot.Elements<C.ValueAxis>().Last().GetFirstChild<C.Scaling>()!.AddChild(new C.MaxAxisValue { Val = 15d }, true);
        });
        string native = WordChartXml.Read(chart).OuterXml;
        Assert.True(chart.TryGetOfficeSnapshot(out OfficeChartSnapshot snapshot));
        Assert.Equal(15d, snapshot.Layout.VerticalAxisMaximum);
        Assert.Contains(OfficeChartDrawingRenderer.Render(snapshot).Elements,
            element => element is OfficeDrawingGroup);
        Assert.Equal(native, WordChartXml.Read(chart).OuterXml);
    }

    [Fact]
    public void Snapshot_ClipsScatterPointsOutsideExplicitHorizontalBounds() {
        using var document = WordDocument.Create();
        var chart = document.AddChart(OfficeChartType.Scatter,new OfficeChartData(new[] { "A", "B", "C" }, new[] {
            new OfficeSeries("Values", new[] { 1d, 2d, 3d }) { XValues = new[] { 1d, 2d, 3d } } }));
        WordChartXml.Edit(document, chart, space => {
            var plot = space.GetFirstChild<C.Chart>()!.PlotArea!;
            plot.Elements<C.ValueAxis>().First().GetFirstChild<C.Scaling>()!.AddChild(new C.MaxAxisValue { Val = 2d }, true);
        });
        string native = WordChartXml.Read(chart).OuterXml;
        Assert.True(chart.TryGetOfficeSnapshot(out OfficeChartSnapshot snapshot));
        Assert.Equal(2d, snapshot.Layout.HorizontalAxisMaximum);
        Assert.Contains(OfficeChartDrawingRenderer.Render(snapshot).Elements,
            element => element is OfficeDrawingGroup);
        Assert.Equal(native, WordChartXml.Read(chart).OuterXml);
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void Snapshot_ClipsAreaBaselineOutsideExplicitVerticalBounds(bool positive) {
        using var document = WordDocument.Create();
        var chart = document.AddChart(OfficeChartType.Area,new OfficeChartData(new[] { "A", "B" }, new[] {
            new OfficeSeries("Values", positive ? new[] { 10d, 20d } : new[] { -10d, -20d }) }));
        WordChartXml.Edit(document, chart, space => {
            var axis = space.GetFirstChild<C.Chart>()!.PlotArea!.Elements<C.ValueAxis>().Single();
            axis.GetFirstChild<C.Scaling>()!.AddChild(positive ? new C.MinAxisValue { Val = 5d } : new C.MaxAxisValue { Val = -5d }, true);
            if (!positive) axis.GetFirstChild<C.Crosses>()!.Val = C.CrossesValues.Minimum;
        });
        string native = WordChartXml.Read(chart).OuterXml;
        Assert.True(chart.TryGetOfficeSnapshot(out OfficeChartSnapshot snapshot));
        Assert.Contains(OfficeChartDrawingRenderer.Render(snapshot).Elements,
            element => element is OfficeDrawingGroup);
        Assert.Equal(native, WordChartXml.Read(chart).OuterXml);
    }

    [Theory]
    [InlineData(OfficeChartType.ColumnClustered)]
    [InlineData(OfficeChartType.BarClustered)]
    public void Snapshot_DeletedAxesSuppressTheirLines(OfficeChartType kind) {
        using var document = WordDocument.Create();
        var chart = Create(document, kind);
        WordChartXml.Edit(document, chart, space => {
            foreach (var axis in space.Descendants().Where(e => e is C.CategoryAxis or C.ValueAxis))
                axis.GetFirstChild<C.Delete>()!.Val = true;
        });
        Assert.True(chart.TryGetOfficeSnapshot(out var snapshot));
        Assert.False(snapshot.Layout.ShowCategoryAxisLine);
        Assert.False(snapshot.Layout.ShowValueAxisLine);
    }

    [Theory]
    [InlineData(OfficeChartType.ColumnClustered, "high", OfficeChartAxisTickLabelPosition.High)]
    [InlineData(OfficeChartType.ColumnClustered, "low", OfficeChartAxisTickLabelPosition.Low)]
    [InlineData(OfficeChartType.BarClustered, "high", OfficeChartAxisTickLabelPosition.High)]
    public void Snapshot_MapsPhysicalTickLabelPlacement(OfficeChartType kind, string placement, OfficeChartAxisTickLabelPosition expected) {
        using var document = WordDocument.Create();
        var chart = Create(document, kind);
        WordChartXml.Edit(document, chart, space => {
            var axis = space.Descendants<C.ValueAxis>().Single();
            axis.GetFirstChild<C.TickLabelPosition>()!.Val = placement == "high" ? C.TickLabelPositionValues.High : C.TickLabelPositionValues.Low;
        });
        Assert.True(chart.TryGetOfficeSnapshot(out var snapshot));
        Assert.Equal(expected, kind == OfficeChartType.BarClustered ? snapshot.Layout.HorizontalAxisTickLabelPosition : snapshot.Layout.VerticalAxisTickLabelPosition);
    }

    [Theory]
    [InlineData("m/d/yyyy")]
    [InlineData("# ?/?")]
    [InlineData("0.00E+00")]
    [InlineData("[>=100]0;0")]
    [InlineData(@"0\%")]
    [InlineData("0\"%\"")]
    public void Snapshot_KeepsSpreadsheetAxisFormats(string format) {
        using var document = WordDocument.Create();
        var chart = Create(document, OfficeChartType.Line);
        WordChartXml.Edit(document, chart, space => space.Descendants<C.ValueAxis>().Single().GetFirstChild<C.NumberingFormat>()!.FormatCode = format);
        Assert.True(chart.TryGetOfficeSnapshot(out var snapshot));
        Assert.Equal(format, snapshot.Layout.VerticalAxisNumberFormat);
    }

    [Fact]
    public void Snapshot_DrawsInvalidAxisFormatAsGeneral() {
        using var document = WordDocument.Create();
        var chart = Create(document, OfficeChartType.Line);
        WordChartXml.Edit(document, chart, space => space.Descendants<C.ValueAxis>().Single().GetFirstChild<C.NumberingFormat>()!.FormatCode = "0.0\"x");
        Assert.True(chart.TryGetOfficeSnapshot(out var snapshot));
        Assert.Null(snapshot.Layout.VerticalAxisNumberFormat);
    }

    [Theory]
    [InlineData(20, 0)]
    [InlineData(60, 50)]
    public void Snapshot_PreservesNativeBarSpacing(int gap, int overlap) {
        using var document = WordDocument.Create();
        var chart = Create(document, OfficeChartType.ColumnClustered);
        WordChartXml.Edit(document, chart, space => {
            C.BarChart bars = space.Descendants<C.BarChart>().Single();
            bars.GetFirstChild<C.GapWidth>()!.Val = checked((ushort)gap);
            bars.GetFirstChild<C.Overlap>()!.Val = checked((sbyte)overlap);
        });

        Assert.True(chart.TryGetOfficeSnapshot(out OfficeChartSnapshot snapshot));
        Assert.Equal(gap, snapshot.Layout.BarGapWidthPercent);
        Assert.Equal(overlap, snapshot.Layout.BarOverlapPercent);
    }

    [Theory]
    [InlineData("titleShape")]
    [InlineData("legendShape")]
    [InlineData("axisTitleLayout")]
    public void Snapshot_RejectsUnrepresentedPresentation(string feature) {
        using var document = WordDocument.Create();
        var chart = Create(document, OfficeChartType.ColumnClustered);
        WordChartXml.Edit(document, chart, space => {
            var native = space.GetFirstChild<C.Chart>()!;
            if (feature == "axisTitleLayout") {
                var title = new C.Title(new C.ChartText(new C.RichText(new A.BodyProperties(), new A.ListStyle(), new A.Paragraph(new A.Run(new A.Text("Axis"))))),
                    new C.Layout(new C.ManualLayout(new C.Left { Val = .3 })));
                native.PlotArea!.GetFirstChild<C.ValueAxis>()!.AddChild(title, true);
            } else if (feature == "legendShape") {
                native.GetFirstChild<C.Legend>()!.AddChild(new C.ChartShapeProperties(new A.GradientFill()), true);
            } else {
                native.GetFirstChild<C.Title>()!.AddChild(new C.ChartShapeProperties(
                    new A.SolidFill(new A.RgbColorModelHex { Val = "FF0000" })), true);
            }
        });
        Assert.False(chart.TryGetOfficeSnapshot(out _));
    }

    [Fact]
    public void Snapshot_KeepsDateFormattingOnNumericCategoryLabels() {
        using var document = WordDocument.Create();
        var chart = document.AddChart(OfficeChartType.Area,new OfficeChartData(
            new[] { "1", "2" }, new[] { new OfficeSeries("Values", new[] { 3d, 4d }) }));
        WordChartXml.Edit(document, chart, space => {
            var categoryAxis = space.Descendants<C.CategoryAxis>().Single();
            categoryAxis.GetFirstChild<C.NumberingFormat>()!.FormatCode = "m/d/yyyy";
        });
        Assert.True(chart.TryGetOfficeSnapshot(out var snapshot));
        Assert.Equal("m/d/yyyy", snapshot.Layout.CategoryAxisNumberFormat);
    }

    [Fact]
    public void Snapshot_DrawsLabelsWithOnlyALegendKey() {
        using var document = WordDocument.Create();
        var chart = Create(document, OfficeChartType.Pie);
        WordChartXml.Edit(document, chart, space => space.Descendants<C.PieChart>().Single()
            .AddChild(new C.DataLabels(new C.ShowLegendKey { Val = true }), true));
        Assert.True(chart.TryGetOfficeSnapshot(out OfficeChartSnapshot snapshot));
        int Shapes(OfficeChartSnapshot source) => OfficeChartDrawingRenderer.Render(source).Shapes.Count();
        Assert.Equal(snapshot.Data.Categories.Count, Shapes(snapshot) - Shapes(snapshot with { Layout = snapshot.Layout with { ShowDataLabels = false } }));
    }

    [Fact]
    public void Images_DrawBubbleSizesAsLabels() {
        using var document = WordDocument.Create();
        var chart = document.AddChart(OfficeChartType.Bubble, new OfficeChartData(new[] { "A", "B" }, new[] {
            OfficeSeries.CreateBubble("Values", new[] { 1d, 2d }, new[] { 3d, 4d }, new[] { 512.5d, 610d }) }));
        WordChartXml.Edit(document, chart, space => space.Descendants<C.BubbleChart>().Single()
            .AddChild(new C.DataLabels(new C.ShowBubbleSize { Val = true }), true));
        Assert.True(chart.TryGetOfficeSnapshot(out var snapshot));
        string svg = OfficeDrawingSvgExporter.ToSvg(OfficeChartDrawingRenderer.Render(snapshot));
        Assert.Contains(">512.5<", svg);
        Assert.Contains(">610<", svg);
    }

    [Fact]
    public void Snapshot_SeriesLabelSuppressionHidesTheGroupLabelsOfThatSeries() {
        using var document = WordDocument.Create();
        var chart = Create(document, OfficeChartType.ColumnClustered);
        WordChartXml.Edit(document, chart, space => {
            var bars = space.GetFirstChild<C.Chart>()!.PlotArea!.GetFirstChild<C.BarChart>()!;
            bars.AddChild(new C.DataLabels(new C.ShowValue { Val = true }), true);
            bars.GetFirstChild<C.BarChartSeries>()!.AddChild(
                new C.DataLabels(new C.ShowValue { Val = false }), true);
        });
        Assert.True(chart.TryGetOfficeSnapshot(out var snapshot));
        Assert.False(snapshot.Layout.ShowDataLabels);
    }

    [Theory]
    [InlineData(OfficeChartType.Pie)]
    [InlineData(OfficeChartType.Doughnut)]
    public void Snapshot_RejectsUnrepresentedUniformRadialPalette(OfficeChartType kind) {
        using var document = WordDocument.Create();
        var chart = Create(document, kind);
        WordChartXml.Edit(document, chart, space => space.Descendants<C.VaryColors>().Single().Val = false);
        Assert.False(chart.TryGetOfficeSnapshot(out _));
    }

    [Fact]
    public void Snapshot_RejectsBubblePointMarkersWithoutChangingNativeXml() {
        using var document = WordDocument.Create();
        var chart = document.AddChart(OfficeChartType.Bubble,new OfficeChartData(new[] { "A", "B" }, new[] {
            OfficeSeries.CreateBubble("Values", new[] { 1d, 2d }, new[] { 3d, 4d }, new[] { 1d, 2d })
        }));
        WordChartXml.Edit(document, chart, space => space.Descendants<C.BubbleChartSeries>().Single().AddChild(
            new C.DataPoint(new C.Index { Val = 0 }, new C.Marker(new C.Symbol { Val = C.MarkerStyleValues.Square })), true));
        string xml = WordChartXml.Read(chart).OuterXml;
        Assert.False(chart.TryGetOfficeSnapshot(out _));
        Assert.Equal(xml, WordChartXml.Read(chart).OuterXml);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void Snapshot_RejectsAmbiguousAxisSides(bool secondaryLeft) {
        using var document = WordDocument.Create();
        var secondary = new OfficeSeries("Second", new[] { 30d, 40d }) {
            ShowMarkers = true,
            ChartType = OfficeChartType.Line,
            AxisGroup = OfficeChartAxisGroup.Secondary
        };
        var chart = document.AddChart(OfficeChartType.ColumnClustered,new OfficeChartData(new[] { "A", "B" }, new[] {
            new OfficeSeries("First", new[] { 3d, 4d }), secondary
        }));
        WordChartXml.Edit(document, chart, space => {
            var axes = space.Descendants<C.ValueAxis>().ToArray();
            axes[secondaryLeft ? 1 : 0].AxisPosition!.Val = secondaryLeft ? C.AxisPositionValues.Left : C.AxisPositionValues.Right;
        });
        Assert.False(chart.TryGetOfficeSnapshot(out _));
    }

    [Fact]
    public void Snapshot_MapsUniformTitleTextAndRejectsMixedRuns() {
        using var document = WordDocument.Create();
        var chart = Create(document, OfficeChartType.ColumnClustered);
        static A.Paragraph TitleParagraph(C.ChartSpace space) => space.GetFirstChild<C.Chart>()!.Title!.GetFirstChild<C.ChartText>()!.GetFirstChild<C.RichText>()!.Descendants<A.Paragraph>().Single();
        WordChartXml.Edit(document, chart, space => {
            var run = TitleParagraph(space).GetFirstChild<A.Run>()!;
            run.PrependChild(new A.RunProperties(new A.SolidFill(new A.RgbColorModelHex { Val = "224466" })) {
                FontSize = 2400, Bold = true, Italic = true, Underline = A.TextUnderlineValues.Single
            });
        });
        Assert.True(chart.TryGetOfficeSnapshot(out var snapshot));
        Assert.Equal(24d, snapshot.Style.TitleFontSize.ToPoints());
        Assert.Equal(OfficeFontStyle.Bold | OfficeFontStyle.Italic | OfficeFontStyle.Underline, snapshot.Style.TitleFontStyle);
        Assert.Equal(OfficeColor.FromRgb(34, 68, 102), snapshot.Style.TitleColor);
        WordChartXml.Edit(document, chart, space =>
            TitleParagraph(space).Append(new A.Run(new A.RunProperties { FontSize = 1200 }, new A.Text("Different"))));
        Assert.False(chart.TryGetOfficeSnapshot(out _));
    }

    [Fact]
    public void Snapshot_MapsUniformLegendAndAxisText() {
        using var document = WordDocument.Create();
        var chart = Create(document, OfficeChartType.Line);
        C.TextProperties Text(int size, string color) => new(new A.BodyProperties(), new A.ListStyle(),
            new A.Paragraph(new A.ParagraphProperties(new A.DefaultRunProperties(new A.SolidFill(new A.RgbColorModelHex { Val = color })) { FontSize = size, Bold = true })));
        WordChartXml.Edit(document, chart, space => {
            var native = space.GetFirstChild<C.Chart>()!;
            native.Legend!.AddChild(Text(1400, "224466"), true);
            foreach (var axis in native.PlotArea!.ChildElements.OfType<OpenXmlCompositeElement>().Where(axis => axis is C.CategoryAxis or C.ValueAxis)) axis.AddChild(Text(1000, "667788"), true);
        });
        Assert.True(chart.TryGetOfficeSnapshot(out var snapshot));
        Assert.Equal(14d, snapshot.Layout.LegendFontSize.ToPoints());
        Assert.Equal(10d, snapshot.Layout.AxisLabelFontSize.ToPoints());
        Assert.Equal(OfficeFontStyle.Bold, snapshot.Layout.LegendFontStyle);
        Assert.Equal(OfficeColor.FromRgb(34, 68, 102), snapshot.Style.LegendTextColor);
        Assert.Equal(OfficeColor.FromRgb(102, 119, 136), snapshot.Style.MutedTextColor);
    }

    [Theory]
    [InlineData("+mn-lt", false)]
    [InlineData("+mj-lt", true)]
    public void Snapshot_ResolvesThemeTypefaceTokensInLegendText(string token, bool major) {
        using var document = WordDocument.Create();
        var chart = Create(document, OfficeChartType.Line);
        WordChartXml.Edit(document, chart, space => {
            var native = space.GetFirstChild<C.Chart>()!;
            OpenXmlCompositeElement[] owners = new OpenXmlCompositeElement[] { native.Legend! }
                .Concat(native.PlotArea!.ChildElements.OfType<OpenXmlCompositeElement>()
                    .Where(axis => axis is C.CategoryAxis or C.ValueAxis)).ToArray();
            foreach (OpenXmlCompositeElement owner in owners)
                owner.AddChild(new C.TextProperties(new A.BodyProperties(), new A.ListStyle(),
                    new A.Paragraph(new A.ParagraphProperties(
                        new A.DefaultRunProperties(new A.LatinFont { Typeface = token })))), true);
        });

        Assert.True(chart.TryGetOfficeSnapshot(out var snapshot));
        A.FontScheme fonts = WordPartXml.Theme(document)!.ThemeElements!.FontScheme!;
        string? expected = major ? fonts.MajorFont!.LatinFont!.Typeface!.Value :
            fonts.MinorFont!.LatinFont!.Typeface!.Value;
        Assert.Equal(expected, snapshot.Layout.LegendFontFamily);
    }

    [Theory]
    [InlineData("legend")]
    [InlineData("axis")]
    public void Snapshot_MapsListLevelTextDefaults(string ownerName) {
        using var document = WordDocument.Create();
        var chart = Create(document, OfficeChartType.Line);
        WordChartXml.Edit(document, chart, space => {
            var native = space.GetFirstChild<C.Chart>()!;
            OpenXmlCompositeElement owner = ownerName == "legend" ? native.Legend! : native.PlotArea!.GetFirstChild<C.ValueAxis>()!;
            // The shared axis role requires uniform category/value label formatting.
            var owners = ownerName == "legend" ? new[] { owner } : native.PlotArea!.ChildElements.OfType<OpenXmlCompositeElement>().Where(axis => axis is C.CategoryAxis or C.ValueAxis).ToArray();
            foreach (var area in owners) area.AddChild(new C.TextProperties(new A.BodyProperties(),
                new A.ListStyle(new A.Level1ParagraphProperties(new A.DefaultRunProperties(new A.SolidFill(new A.RgbColorModelHex { Val = "224466" })) { FontSize = 1600, Bold = true })),
                new A.Paragraph()), true);
        });
        Assert.True(chart.TryGetOfficeSnapshot(out var snapshot));
        Assert.Equal(16d, (ownerName == "legend" ? snapshot.Layout.LegendFontSize : snapshot.Layout.AxisLabelFontSize).ToPoints());
        Assert.Equal(OfficeFontStyle.Bold, ownerName == "legend" ? snapshot.Layout.LegendFontStyle : snapshot.Layout.AxisTextFontStyle);
        Assert.Equal(OfficeColor.FromRgb(34, 68, 102), ownerName == "legend" ? snapshot.Style.LegendTextColor : snapshot.Style.MutedTextColor);
    }

    [Fact]
    public void Snapshot_RejectsAxisTitleShapeAppearance() {
        using var document = WordDocument.Create();
        var chart = Create(document, OfficeChartType.Line);
        WordChartXml.Edit(document, chart, space => {
            var axis = space.Descendants<C.ValueAxis>().Single();
            axis.AddChild(new C.Title(new C.ChartText(new C.RichText(new A.BodyProperties(), new A.ListStyle(), new A.Paragraph(new A.Run(new A.Text("Axis"))))),
                new C.ChartShapeProperties(new A.SolidFill(new A.RgbColorModelHex { Val = "FF0000" }))), true);
        });
        Assert.False(chart.TryGetOfficeSnapshot(out _));
    }

    [Theory]
    [InlineData("# ?/?")]
    [InlineData("0.00E+00")]
    [InlineData("[>=100]0;0")]
    public void Snapshot_KeepsSpreadsheetNumericCategoryFormats(string format) {
        using var document = WordDocument.Create();
        var chart = Create(document, OfficeChartType.Line);
        WordChartXml.Edit(document, chart, native => {
            var categories = native.Descendants<C.CategoryAxisData>().Single();
            categories.RemoveAllChildren();
            categories.Append(new C.NumberLiteral(new C.FormatCode("General"), new C.PointCount { Val = 2 },
                new C.NumericPoint(new C.NumericValue("1")) { Index = 0 }, new C.NumericPoint(new C.NumericValue("2")) { Index = 1 }));
            native.Descendants<C.CategoryAxis>().Single().GetFirstChild<C.NumberingFormat>()!.FormatCode = format;
        });
        Assert.True(chart.TryGetOfficeSnapshot(out var snapshot));
        Assert.Equal(format, snapshot.Layout.CategoryAxisNumberFormat);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void Snapshot_RejectsUnrepresentedRadarAxisSettings(bool title) {
        using var document = WordDocument.Create();
        var chart = Create(document, OfficeChartType.Radar);
        if (title) chart.CategoryAxisTitle("Categories");
        else WordChartXml.Edit(document, chart, space =>
            space.GetFirstChild<C.Chart>()!.PlotArea!.GetFirstChild<C.ValueAxis>()!.Scaling!.AddChild(new C.MaxAxisValue { Val = 10 }, true));
        Assert.False(chart.TryGetOfficeSnapshot(out _));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void Snapshot_RejectsUnsupportedChartSurfaceTransforms(bool outline) {
        using var document = WordDocument.Create();
        var chart = Create(document, OfficeChartType.Pie);
        var color = new A.RgbColorModelHex { Val = "123456" };
        color.Append(new A.Gamma());
        var fill = new A.SolidFill(color);
        var shape = outline ? new C.ShapeProperties(new A.Outline(fill)) : new C.ShapeProperties(fill);
        WordChartXml.Edit(document, chart, space => space.AddChild(shape, true));
        Assert.False(chart.TryGetOfficeSnapshot(out _));
    }

    [Theory]
    [InlineData(OfficeChartType.Line)]
    [InlineData(OfficeChartType.Bubble)]
    public void Snapshot_SourceLinkedAxisFormatsUseTheValueCache(OfficeChartType kind) {
        using var document = WordDocument.Create();
        var data = new OfficeChartData(new[] { "A", "B" }, new[] {
            kind == OfficeChartType.Bubble
                ? OfficeSeries.CreateBubble("Values", new[] { 1d, 2d }, new[] { 3d, 4d }, new[] { 5d, 6d })
                : new OfficeSeries("Values", new[] { 3d, 4d }) });
        var chart = document.AddChart(kind,data);
        Assert.True(chart.TryGetOfficeSnapshot(out _));
        WordChartXml.Edit(document, chart, space => space.Descendants<C.ValueAxis>().Last().NumberingFormat!.SourceLinked = true);
        Assert.True(chart.TryGetOfficeSnapshot(out _));
    }

    [Fact]
    public void Snapshot_AllowsGeneralSourceLinkedFormatWithoutWorkbook() {
        using var document = WordDocument.Create();
        var chart = Create(document, OfficeChartType.Line);
        WordChartXml.Edit(document, chart, space => {
            space.GetFirstChild<C.ExternalData>()?.Remove();
            C.ValueAxis axis = space.Descendants<C.ValueAxis>().Single();
            axis.NumberingFormat!.SourceLinked = true;
        });
        Assert.True(chart.TryGetOfficeSnapshot(out var snapshot));
        Assert.Equal(OfficeChartType.Line, snapshot.ChartType);
        chart.UpdateData(snapshot.Data);
        Assert.False(WordChartXml.Read(chart).Descendants<C.ValueAxis>().Single().NumberingFormat!.SourceLinked!.Value);
        using var package = new System.IO.MemoryStream(document.ToBytes());
        using var reopened = WordDocument.Load(package);
        Assert.True(Assert.Single(reopened.Charts).TryGetOfficeSnapshot(out _));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void Snapshot_MapsNativeCrossingToTheAxisThatDeclaresIt(bool valueAxis) {
        using var document = WordDocument.Create();
        var chart = Create(document, OfficeChartType.ColumnClustered);
        WordChartXml.Edit(document, chart, space => {
            var plot = space.GetFirstChild<C.Chart>()!.PlotArea!;
            OpenXmlCompositeElement axis = valueAxis ? plot.GetFirstChild<C.ValueAxis>()! : plot.GetFirstChild<C.CategoryAxis>()!;
            axis.GetFirstChild<C.Crosses>()!.Val = C.CrossesValues.Maximum;
        });
        string native = WordChartXml.Read(chart).OuterXml;
        Assert.True(chart.TryGetOfficeSnapshot(out var snapshot));
        // crosses="max" on the value axis moves that (vertical) axis after the last category;
        // on the category axis it moves the (horizontal) category axis to the top of the value range.
        Assert.Equal(valueAxis ? OfficeChartAxisCrossingPosition.AutoZero : OfficeChartAxisCrossingPosition.Maximum,
            snapshot.Layout!.HorizontalAxisCrossingPosition);
        Assert.Equal(valueAxis ? OfficeChartAxisCrossingPosition.Maximum : OfficeChartAxisCrossingPosition.AutoZero,
            snapshot.Layout.VerticalAxisCrossingPosition);
        Assert.Equal(native, WordChartXml.Read(chart).OuterXml);
    }

    [Fact]
    public void Snapshot_ProjectsEmptyCellsAndNegativeValues() {
        using var document = WordDocument.Create();
        var chart = document.AddChart(OfficeChartType.Line, new OfficeChartData(new[] { "A", "B", "C" },
            new[] { new OfficeSeries("Values", new[] { 3d, 4d, -2d }) }));
        WordChartXml.Edit(document, chart, space => {
            space.Descendants<C.Values>().Single().Descendants<C.NumericPoint>().ElementAt(1).Remove();
            space.GetFirstChild<C.Chart>()!.GetFirstChild<C.DisplayBlanksAs>()!.Val = C.DisplayBlanksAsValues.Span;
        });

        Assert.True(chart.TryGetOfficeSnapshot(out var snapshot));
        Assert.Equal(new[] { 3d, double.NaN, -2d }, snapshot.Data.Series.Single().Values);
        Assert.Equal(OfficeChartBlankDisplay.Span, snapshot.Layout.BlankDisplay);
    }

    [Fact]
    public void Snapshot_KeepsASeriesWhoseCellsAreAllEmpty() {
        using var document = WordDocument.Create();
        var chart = document.AddChart(OfficeChartType.Line, new OfficeChartData(new[] { "A", "B" }, new[] {
            new OfficeSeries("Values", new[] { 3d, 4d }), new OfficeSeries("Pending", new[] { 1d, 2d }) }));
        WordChartXml.Edit(document, chart, space => {
            var pending = space.Descendants<C.LineChartSeries>().ElementAt(1);
            foreach (var point in pending.GetFirstChild<C.Values>()!.Descendants<C.NumericPoint>().ToArray()) point.Remove();
        });

        Assert.True(chart.TryGetOfficeSnapshot(out var snapshot));
        Assert.Equal(new[] { double.NaN, double.NaN }, snapshot.Data.Series[1].Values);
    }

    [Fact]
    public void Snapshot_ProjectsLogarithmicAxesAndManualPlotLayout() {
        using var document = WordDocument.Create();
        var chart = Create(document, OfficeChartType.ColumnClustered);
        WordChartXml.Edit(document, chart, space => {
            var native = space.GetFirstChild<C.Chart>()!;
            native.PlotArea!.GetFirstChild<C.ValueAxis>()!.Scaling!.PrependChild(new C.LogBase { Val = 10 });
            native.PlotArea.RemoveAllChildren<C.Layout>();
            native.PlotArea.PrependChild(new C.Layout(new C.ManualLayout(new C.LeftMode { Val = C.LayoutModeValues.Edge },
                new C.TopMode { Val = C.LayoutModeValues.Edge }, new C.Left { Val = 0.2 }, new C.Top { Val = 0.2 })));
        });

        Assert.True(chart.TryGetOfficeSnapshot(out var snapshot));
        Assert.Equal(10D, snapshot.Layout.VerticalAxisLogBase);
        Assert.Equal(0.2D, snapshot.Layout.PlotAreaLayout!.X);
    }

    [Theory]
    [InlineData(null)]
    [InlineData("Revenue")]
    public void Charts_DeleteTheAutomaticTitleOnlyWhenWrittenWithoutATitle(string? title) {
        using var document = WordDocument.Create();
        var chart = document.AddChart(OfficeChartType.ColumnClustered, new OfficeChartData(new[] { "A", "B" },
            new[] { new OfficeSeries("Values", new[] { 3d, 4d }) }), new OfficeIMO.Word.WordChartOptions { Title = title });

        Assert.Equal(title == null, WordChartXml.Read(chart).GetFirstChild<C.Chart>()!.AutoTitleDeleted!.Val!.Value);
    }

    private static WordChart Create(WordDocument document, OfficeChartType kind) => document.AddChart(kind, new OfficeChartData(new[] { "A", "B" }, new[] { new OfficeSeries("Values", new[] { 3d, 4d }) }), new OfficeIMO.Word.WordChartOptions { Title = "Chart" });
}
