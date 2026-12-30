using OfficeIMO.Drawing;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Pdf;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using Xunit;
using A = DocumentFormat.OpenXml.Drawing;
using C = DocumentFormat.OpenXml.Drawing.Charts;
using OfficeIMO.TestSupport.OpenXml;

namespace OfficeIMO.Tests;

public sealed class WordChartOfficeSnapshotTests {
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void OfficeSnapshot_RejectsScriptSpecificSecondaryTitleTypeface(bool eastAsian) {
        using var document = WordDocument.Create();
        var chart = document.AddChart(OfficeChartType.ColumnClustered,            new OfficeChartData(new[] { "A" }, new[] {
                new OfficeSeries("Count", new[] { 100D }),
                new OfficeSeries("Ratio", new[] { 1D }) {
                    ShowMarkers = true,
                    ChartType = OfficeChartType.Line,
                    AxisGroup = OfficeChartAxisGroup.Secondary
                }
            }));
        chart.SecondaryValueAxis(new OfficeChartValueAxisLayout().WithTitle("Ratio"));
        Assert.True(chart.TryGetOfficeSnapshot(out _));
        WordChartXml.Edit(document, chart, space => {
            var title = space.Descendants<C.ValueAxis>()
                .Single(axis => axis.AxisPosition!.Val!.Value == C.AxisPositionValues.Right).GetFirstChild<C.Title>()!;
            var run = title.Descendants<A.Run>().First();
            var properties = run.RunProperties ?? new A.RunProperties();
            if (properties.Parent == null) run.PrependChild(properties);
            if (eastAsian) properties.Append(new A.EastAsianFont { Typeface = "SimSun" });
            else properties.Append(new A.ComplexScriptFont { Typeface = "Arial" });
        });
        Assert.False(chart.TryGetOfficeSnapshot(out _));
    }

    [Fact]
    public void OfficeSnapshot_DrawsAllSeriesOnTheVisibleAxisWhenThePrimaryOneIsDeleted() {
        using var document = WordDocument.Create();
        var chart = document.AddChart(OfficeChartType.ColumnClustered,new OfficeChartData(new[] { "A" }, new[] {
            new OfficeSeries("Count", new[] { 100d }),
            new OfficeSeries("Ratio", new[] { 1d }) {
                ShowMarkers = true,
                ChartType = OfficeChartType.Line,
                AxisGroup = OfficeChartAxisGroup.Secondary
            }
        }));
        chart.SecondaryValueAxis(new OfficeChartValueAxisLayout().WithTitle("Ratio"));
        WordChartXml.Edit(document, chart, space => {
            var primary = space.Descendants<C.ValueAxis>()
                .Single(axis => axis.AxisPosition!.Val!.Value == C.AxisPositionValues.Left);
            primary.AddChild(new C.Delete { Val = true }, true);
        });
        Assert.True(chart.TryGetOfficeSnapshot(out OfficeChartSnapshot snapshot));
        string[] labels = OfficeChartDrawingRenderer.Render(snapshot).Elements.OfType<OfficeDrawingText>().Select(text => text.Text).ToArray();
        // One scale up to 120 serves both series.
        Assert.Single(labels, "120");
        Assert.DoesNotContain("1.2", labels);
    }

    [Fact]
    public void OfficeSnapshot_RejectsUnresolvedSecondaryAxisTitleReference() {
        using var document = WordDocument.Create();
        var chart = document.AddChart(OfficeChartType.ColumnClustered,new OfficeChartData(new[] { "A" }, new[] {
            new OfficeSeries("Count", new[] { 100d }),
            new OfficeSeries("Ratio", new[] { 1d }) {
                ShowMarkers = true,
                ChartType = OfficeChartType.Line,
                AxisGroup = OfficeChartAxisGroup.Secondary
            }
        }));
        chart.SecondaryValueAxis(new OfficeChartValueAxisLayout().WithTitle("Ratio"));
        WordChartXml.Edit(document, chart, space => {
            var secondary = space.Descendants<C.ValueAxis>()
                .Single(axis => axis.AxisPosition!.Val!.Value == C.AxisPositionValues.Right);
            var text = secondary.GetFirstChild<C.Title>()!.GetFirstChild<C.ChartText>()!;
            text.RemoveAllChildren();
            text.Append(new C.StringReference(new C.Formula("Sheet1!$A$1")));
        });
        Assert.False(chart.TryGetOfficeSnapshot(out _));
    }

    [Fact]
    public void OfficeSnapshot_RejectsMultiPointSecondaryTitleCache() {
        using var document = WordDocument.Create();
        var chart = document.AddChart(OfficeChartType.ColumnClustered,new OfficeChartData(new[] { "A" }, new[] {
            new OfficeSeries("Count", new[] { 100d }),
            new OfficeSeries("Ratio", new[] { 1d }) {
                ShowMarkers = true,
                ChartType = OfficeChartType.Line,
                AxisGroup = OfficeChartAxisGroup.Secondary
            }
        }));
        chart.SecondaryValueAxis(new OfficeChartValueAxisLayout().WithTitle("Ratio"));
        WordChartXml.Edit(document, chart, space => {
            var secondary = space.Descendants<C.ValueAxis>()
                .Single(axis => axis.AxisPosition!.Val!.Value == C.AxisPositionValues.Right);
            var title = secondary.GetFirstChild<C.Title>()!;
            title.RemoveAllChildren<C.ChartText>();
            title.AddChild(new C.ChartText(new C.StringReference(new C.Formula("Sheet1!$A$1:$A$2"),
                new C.StringCache(new C.PointCount { Val = 2 },
                    new C.StringPoint(new C.NumericValue("Revenue")) { Index = 0 },
                    new C.StringPoint(new C.NumericValue("Percent")) { Index = 1 }))), true);
        });
        Assert.False(chart.TryGetOfficeSnapshot(out _));
    }

    [Fact]
    public void OfficeSnapshot_ProjectsLogarithmicReversedSecondaryAxis() {
        using var document = WordDocument.Create();
        var chart = document.AddChart(OfficeChartType.ColumnClustered, new OfficeChartData(new[] { "A", "B", "C" }, new[] {
            new OfficeSeries("Count", new[] { 1d, 2d, 3d }),
            new OfficeSeries("Ratio", new[] { 2d, 30d, 400d }) {
                ShowMarkers = true,
                ChartType = OfficeChartType.Line,
                AxisGroup = OfficeChartAxisGroup.Secondary
            }
        }));
        chart.SecondaryValueAxis(new OfficeChartValueAxisLayout().WithLogarithmicScale(10D).WithReversedScale(true));

        Assert.True(chart.TryGetOfficeSnapshot(out var snapshot));
        OfficeChartValueAxisLayout secondary = snapshot.Layout.SecondaryValueAxis!;
        Assert.Equal((10D, true), (secondary.LogBase, secondary.IsReversed));
        Assert.Equal((false, (double?)null), (snapshot.Layout.ReverseVerticalValueAxis, snapshot.Layout.VerticalAxisLogBase));
    }

    [Fact]
    public void SecondaryAxisScaleUpdatePreservesTitleUntilExplicitlyCleared() {
        using var document = WordDocument.Create();
        var chart = document.AddChart(OfficeChartType.ColumnClustered,new OfficeChartData(new[] { "A" }, new[] {
            new OfficeSeries("Count", new[] { 100d }),
            new OfficeSeries("Ratio", new[] { 1d }) {
                ShowMarkers = true,
                ChartType = OfficeChartType.Line,
                AxisGroup = OfficeChartAxisGroup.Secondary
            }
        }));
        chart.SecondaryValueAxis(new OfficeChartValueAxisLayout().WithTitle("Ratio"));
        chart.SecondaryValueAxis(new OfficeChartValueAxisLayout(minimum: 0, maximum: 2));
        Assert.True(chart.TryGetOfficeSnapshot(out var preserved));
        Assert.Equal("Ratio", preserved.Layout.SecondaryValueAxis!.Title);
        chart.SecondaryValueAxis(new OfficeChartValueAxisLayout().WithTitle(null));
        Assert.True(chart.TryGetOfficeSnapshot(out var cleared));
        Assert.Null(cleared.Layout.SecondaryValueAxis!.Title);
    }

    [Fact]
    public void OfficeSnapshot_RejectsManualSecondaryAxisTitleLayout() {
        using var document = WordDocument.Create();
        var chart = document.AddChart(OfficeChartType.ColumnClustered,new OfficeChartData(new[] { "A" }, new[] {
            new OfficeSeries("Count", new[] { 100d }),
            new OfficeSeries("Ratio", new[] { 1d }) {
                ShowMarkers = true,
                ChartType = OfficeChartType.Line,
                AxisGroup = OfficeChartAxisGroup.Secondary
            }
        }));
        chart.SecondaryValueAxis(new OfficeChartValueAxisLayout().WithTitle("Ratio"));
        WordChartXml.Edit(document, chart, space => {
            var secondary = space.Descendants<C.ValueAxis>()
                .Single(axis => axis.AxisPosition!.Val!.Value == C.AxisPositionValues.Right);
            secondary.GetFirstChild<C.Title>()!.GetFirstChild<C.Layout>()!
                .Append(new C.ManualLayout(new C.Left { Val = .3 }));
        });
        Assert.False(chart.TryGetOfficeSnapshot(out _));
    }

    [Fact]
    public void AuthoredSeriesMaterializesPaletteAndAutomaticFillUsesTheTheme() {
        using var document = WordDocument.Create();
        var chart = document.AddChart(OfficeChartType.ColumnClustered,            new OfficeChartData(new[] { "A" }, new[] { new OfficeSeries("Values", new[] { 12d }) }));
        Assert.True(chart.TryGetOfficeSnapshot(out var authored));
        Assert.Equal(OfficeChartStyle.Default.GetSeriesColor(0), authored.Data.Series.Single().Color);
        WordChartXml.Edit(document, chart, space => {
            var nativeSeries = space.Descendants<C.BarChartSeries>().Single();
            nativeSeries.GetFirstChild<C.ChartShapeProperties>()!.Remove();
            nativeSeries.GetFirstChild<C.Index>()!.Val = 5;
        });
        // Office colours a series without a stored fill by its c:idx: index 5 is accent 6.
        Assert.True(chart.TryGetOfficeSnapshot(out var automatic));
        DocumentFormat.OpenXml.Drawing.ColorScheme scheme = WordPartXml.Theme(document)!.ThemeElements!.ColorScheme!;
        Assert.Equal(OfficeOpenXmlChartAutomaticColors.Resolve(2, 5, 6, WordNodeXml.Node(scheme), OfficeXmlNode.None),
            automatic.Data.Series.Single().Color);
    }

    [Fact]
    public void SplitPieKeepsThemeColorsWhenTheOneOfItsSecondPlotIsMissing() {
        using var document = WordDocument.Create();
        var chart = document.AddChart(OfficeChartType.PieOfPie,
            new OfficeChartData(new[] { "A", "B", "C", "D", "E" }, new[] { new OfficeSeries("Values", new[] { 5d, 4d, 3d, 2d, 1d }) }));
        WordChartXml.Edit(document, chart, space => {
            foreach (var point in space.Descendants<C.DataPoint>().ToArray()) point.Remove();
        });
        Assert.True(chart.TryGetOfficeSnapshot(out var complete));
        Assert.Equal(6, complete.Style.SeriesPalette.Count);
        WordPartXml.EditTheme(document, theme => {
            var accent = theme.ThemeElements!.ColorScheme!.Accent6Color!;
            accent.RemoveAllChildren();
            accent.Append(new DocumentFormat.OpenXml.Drawing.SystemColor { Val = DocumentFormat.OpenXml.Drawing.SystemColorValues.WindowText });
        });
        Assert.True(chart.TryGetOfficeSnapshot(out var partial));
        Assert.Equal(complete.Style.SeriesPalette.Take(5), partial.Style.SeriesPalette);
    }

    [Fact]
    public void OfficeSnapshot_PreservesFormulaBasedAxisTitleTypeface() {
        using var document = WordDocument.Create();
        var chart = document.AddChart(OfficeChartType.ColumnClustered,            new OfficeChartData(new[] { "A" }, new[] { new OfficeSeries("Values", new[] { 1d }) }));
        chart.CategoryAxisTitle("Units");
        WordChartXml.Edit(document, chart, space => {
            var title = space.Descendants<C.CategoryAxis>().Single().GetFirstChild<C.Title>()!;
            title.RemoveAllChildren<C.ChartText>();
            title.AddChild(new C.ChartText(new C.StringReference(new C.Formula("Sheet1!$A$1"),
                new C.StringCache(new C.PointCount { Val = 1 }, new C.StringPoint(new C.NumericValue("Units")) { Index = 0 }))), true);
            title.AddChild(new C.TextProperties(new DocumentFormat.OpenXml.Drawing.BodyProperties(),
                new DocumentFormat.OpenXml.Drawing.ListStyle(), new DocumentFormat.OpenXml.Drawing.Paragraph(
                    new DocumentFormat.OpenXml.Drawing.ParagraphProperties(new DocumentFormat.OpenXml.Drawing.DefaultRunProperties(
                        new DocumentFormat.OpenXml.Drawing.LatinFont { Typeface = "Georgia" })))), true);
        });
        Assert.True(chart.TryGetOfficeSnapshot(out var snapshot));
        Assert.Equal("Units", snapshot.Layout.CategoryAxisTitle);
        Assert.Equal("Georgia", snapshot.Layout.AxisTitleFontFamily);
    }
    [Fact]
    public void OfficeSnapshot_PreservesIndependentSecondaryTickPresentation() {
        using var document = WordDocument.Create();
        var chart = document.AddChart(OfficeChartType.ColumnClustered,new OfficeChartData(new[] { "A" }, new[] {
            new OfficeSeries("Volume", new[] { 100d }),
            new OfficeSeries("Ratio", new[] { 1d }) {
                ShowMarkers = true,
                ChartType = OfficeChartType.Line,
                AxisGroup = OfficeChartAxisGroup.Secondary
            } }));
        chart.SecondaryValueAxis(new OfficeChartValueAxisLayout(
            majorTickMark: OfficeChartAxisTickMark.Cross,
            minorTickMark: OfficeChartAxisTickMark.Outside));
        var secondary = WordChartXml.Read(chart).Descendants<C.ValueAxis>()
            .Single(axis => axis.AxisPosition!.Val!.Value == C.AxisPositionValues.Right);
        Assert.Single(secondary.Elements<C.MajorTickMark>());
        Assert.Single(secondary.Elements<C.MinorTickMark>());
        Assert.True(chart.TryGetOfficeSnapshot(out var snapshot));
        Assert.Equal(OfficeChartAxisTickMark.Cross, snapshot.Layout.SecondaryValueAxis!.MajorTickMark);
        Assert.Equal(OfficeChartAxisTickMark.Outside, snapshot.Layout.SecondaryValueAxis.MinorTickMark);
    }

    [Fact]
    public void OfficeSnapshot_PreservesIndependentSecondaryAxisLimitsAndFormat() {
        using var document = WordDocument.Create();
        var chart = document.AddChart(OfficeChartType.ColumnClustered,new OfficeChartData(new[] { "A" }, new[] {
            new OfficeSeries("Volume", new[] { 100d }),
            new OfficeSeries("Ratio", new[] { 1d }) {
                ShowMarkers = true,
                ChartType = OfficeChartType.Line,
                AxisGroup = OfficeChartAxisGroup.Secondary
            } }));
        Assert.True(chart.TryGetOfficeSnapshot(out _));
        chart.SecondaryValueAxis(new OfficeChartValueAxisLayout(minimum: 0, maximum: 2,
            majorUnit: 0.5, minorUnit: 0.25, numberFormat: "0%",
            majorTickMark: OfficeChartAxisTickMark.Cross, minorTickMark: OfficeChartAxisTickMark.Outside)
            .WithTitle("Secondary percentage"));
        var secondary = WordChartXml.Read(chart).Descendants<C.ValueAxis>().Single(axis => axis.AxisPosition!.Val!.Value == C.AxisPositionValues.Right);
        Assert.True(chart.TryGetOfficeSnapshot(out var snapshot));
        Assert.Equal(2, snapshot.Layout.SecondaryValueAxis!.Maximum);
        Assert.Equal(0.5, snapshot.Layout.SecondaryValueAxis.MajorUnit);
        Assert.Equal("0%", snapshot.Layout.SecondaryValueAxis.NumberFormat);
        Assert.Equal("Secondary percentage", snapshot.Layout.SecondaryValueAxis.Title);
        var drawing = OfficeChartDrawingRenderer.Render(snapshot);
        Assert.Contains(drawing.Elements.OfType<OfficeDrawingText>(), text =>
            // The secondary value-axis title reads bottom to top beside its tick labels.
            text.Text == "Secondary percentage" && text.RotationDegrees == -90D &&
            text.RotationCenterX + text.Y + text.Height / 2D - text.RotationCenterY > drawing.Width * .9D);
        Assert.Null(snapshot.Layout.VerticalAxisMaximum);
        Assert.Equal(2, secondary.Scaling!.GetFirstChild<C.MaxAxisValue>()!.Val!.Value);
        chart.UpdateData(snapshot.Data);
        using var bytes = new MemoryStream();
        document.Save(bytes); bytes.Position = 0;
        using var reopened = WordDocument.Load(bytes);
        Assert.Empty(reopened.ValidateDocument());
        Assert.True(reopened.Charts.Single().TryGetOfficeSnapshot(out var imported));
        Assert.Equal(2, imported.Layout.SecondaryValueAxis!.Maximum);
        Assert.Equal("0%", imported.Layout.SecondaryValueAxis.NumberFormat);
        Assert.Equal("Secondary percentage", imported.Layout.SecondaryValueAxis.Title);
        Assert.Equal(0.25, imported.Layout.SecondaryValueAxis.MinorUnit);
        Assert.Equal(OfficeChartAxisTickMark.Cross, imported.Layout.SecondaryValueAxis.MajorTickMark);
        Assert.Equal(OfficeChartAxisTickMark.Outside, imported.Layout.SecondaryValueAxis.MinorTickMark);
    }

    [Fact]
    public void OfficeSnapshot_ClipsSecondaryLineOutsideExplicitBounds() {
        using var document = WordDocument.Create();
        var chart = document.AddChart(OfficeChartType.ColumnClustered,            new OfficeChartData(new[] { "A", "B" }, new[] {
                new OfficeSeries("Count", new[] { 100d, 200d }),
                new OfficeSeries("Ratio", new[] { 1d, 3d }) {
                    ShowMarkers = true,
                    ChartType = OfficeChartType.Line,
                    AxisGroup = OfficeChartAxisGroup.Secondary
                } }));
        chart.SecondaryValueAxis(new OfficeChartValueAxisLayout(minimum: 0, maximum: 2));
        Assert.True(chart.TryGetOfficeSnapshot(out OfficeChartSnapshot snapshot));
        Assert.Equal(2d, snapshot.Layout.SecondaryValueAxis!.Maximum);
        Assert.Contains(OfficeChartDrawingRenderer.Render(snapshot).Elements,
            element => element is OfficeDrawingGroup);
    }
    [Fact]
    public void OfficeSnapshot_PreservesInheritedTextFontsAndRejectsConflictingBodyFonts() {
        using var document = WordDocument.Create();
        var chart = document.AddChart(OfficeChartType.ColumnClustered,new OfficeChartData(new[] { "A" },
            new[] { new OfficeSeries("Values", new[] { 1d }) }));
        WordChartXml.Edit(document, chart, space => {
            var native = space.GetFirstChild<C.Chart>()!;
            foreach (var font in native.Descendants<DocumentFormat.OpenXml.Drawing.LatinFont>().ToArray()) font.Remove();
            space.AddChild(new C.TextProperties(new DocumentFormat.OpenXml.Drawing.BodyProperties(), new DocumentFormat.OpenXml.Drawing.ListStyle(),
                new DocumentFormat.OpenXml.Drawing.Paragraph(new DocumentFormat.OpenXml.Drawing.ParagraphProperties(
                    new DocumentFormat.OpenXml.Drawing.DefaultRunProperties(new DocumentFormat.OpenXml.Drawing.LatinFont { Typeface = "Arial" })))), true);
        });
        Assert.True(chart.TryGetOfficeSnapshot(out var snapshot));
        Assert.Equal("Arial", snapshot.Style.FontFamily);
        WordChartXml.Edit(document, chart, space =>
            space.GetFirstChild<C.Chart>()!.GetFirstChild<C.Legend>()!.AddChild(new C.TextProperties(new DocumentFormat.OpenXml.Drawing.BodyProperties(), new DocumentFormat.OpenXml.Drawing.ListStyle(),
                new DocumentFormat.OpenXml.Drawing.Paragraph(new DocumentFormat.OpenXml.Drawing.ParagraphProperties(
                    new DocumentFormat.OpenXml.Drawing.DefaultRunProperties(new DocumentFormat.OpenXml.Drawing.LatinFont { Typeface = "Georgia" })))), true));
        Assert.False(chart.TryGetOfficeSnapshot(out _));
    }

    [Fact]
    public void OfficeSnapshot_RejectsCompoundSurfaceOutlines() {
        using var document = WordDocument.Create();
        var chart = document.AddChart(OfficeChartType.Pie,new OfficeChartData(new[] { "A" }, new[] { new OfficeSeries("Values", new[] { 1d }) }));
        WordChartXml.Edit(document, chart, space => space.AddChild(new C.ShapeProperties(new DocumentFormat.OpenXml.Drawing.Outline(
            new DocumentFormat.OpenXml.Drawing.SolidFill(new DocumentFormat.OpenXml.Drawing.RgbColorModelHex { Val = "112233" })) {
                CompoundLineType = DocumentFormat.OpenXml.Drawing.CompoundLineValues.Double }), true));
        Assert.False(chart.TryGetOfficeSnapshot(out _));
    }

    [Fact]
    public void OfficeSnapshot_PreservesBasicDataLabelsAndDrawsPerPointText() {
        using var document = WordDocument.Create();
        var chart = document.AddChart(OfficeChartType.Pie,new OfficeChartData(new[] { "A", "B" },
            new[] { new OfficeSeries("Share", new[] { 3d, 1d }) }));
        WordChartXml.Edit(document, chart, space => {
            var labels = space.Descendants<C.DataLabels>().Single();
            labels.GetFirstChild<C.ShowPercent>()!.Val = true;
            labels.GetFirstChild<C.ShowCategoryName>()!.Val = true;
            labels.AddChild(new C.Separator(" / "), true);
        });
        Assert.True(chart.TryGetOfficeSnapshot(out var snapshot));
        Assert.True(snapshot.Layout!.ShowDataLabels);
        Assert.True(snapshot.Layout.ShowDataLabelPercentages);
        Assert.True(snapshot.Layout.ShowDataLabelCategoryNames);
        Assert.Equal(" / ", snapshot.Layout.DataLabelSeparator);
        var drawing = OfficeChartDrawingRenderer.Render(snapshot);
        Assert.Contains(drawing.Elements.OfType<OfficeDrawingText>(), text => text.Text.Contains("A / 75%"));
        WordChartXml.Edit(document, chart, space => space.Descendants<C.DataLabels>().Single().AddChild(new C.DataLabel(new C.Index { Val = 0 }, new C.ChartText(new C.RichText(new A.BodyProperties(), new A.ListStyle(),
            new A.Paragraph(new A.Run(new A.Text("Custom")))))), true));
        Assert.True(chart.TryGetOfficeSnapshot(out snapshot));
        Assert.Contains(OfficeChartDrawingRenderer.Render(snapshot).Elements.OfType<OfficeDrawingText>(), text => text.Text == "Custom");
    }
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void OfficeSnapshot_IgnoresPercentFlagOnCartesianLabels(bool showValue) {
        using var document = WordDocument.Create();
        var chart = document.AddChart(OfficeChartType.ColumnClustered,new OfficeChartData(new[] { "A" },
            new[] { new OfficeSeries("Values", new[] { 3d }) }));
        WordChartXml.Edit(document, chart, space => {
            var labels = space.Descendants<C.DataLabels>().Single();
            labels.GetFirstChild<C.ShowPercent>()!.Val = true;
            labels.GetFirstChild<C.ShowValue>()!.Val = showValue;
        });
        Assert.True(chart.TryGetOfficeSnapshot(out var snapshot));
        Assert.False(snapshot.Layout.ShowDataLabelPercentages);
        Assert.Equal(showValue, snapshot.Layout.ShowDataLabels);
        var drawing = OfficeChartDrawingRenderer.Render(snapshot);
        Assert.DoesNotContain(drawing.Elements.OfType<OfficeDrawingText>(), text => text.Text.Contains("%"));
    }
    [Fact]
    public void OfficeSnapshot_PreservesCombinationPlottingOrder() {
        using var document = WordDocument.Create();
        var chart = document.AddChart(OfficeChartType.ColumnClustered,new OfficeChartData(new[] { "A" }, new[] {
            new OfficeSeries("Volume", new[] { 100d }),
            new OfficeSeries("Ratio", new[] { 1d }) { ShowMarkers = true, ChartType = OfficeChartType.Line } }));
        WordChartXml.Edit(document, chart, space => {
            var orders = space.Descendants<C.Order>().ToArray();
            orders[0].Val = 1; orders[1].Val = 0;
        });
        Assert.True(chart.TryGetOfficeSnapshot(out var snapshot));
        Assert.Equal(new[] { "Ratio", "Volume" }, snapshot.Data.Series.Select(item => item.Name));
    }

    [Fact]
    public void OfficeSnapshot_DoesNotFillStandardRadarSeries() {
        using var document = WordDocument.Create();
        var chart = document.AddChart(OfficeChartType.Radar,new OfficeChartData(new[] { "A", "B" },
            new[] { new OfficeSeries("Values", new[] { 1d, 2d }) }));
        WordChartXml.Edit(document, chart, space => space.Descendants<C.RadarStyle>().Single().Val = C.RadarStyleValues.Standard);
        Assert.True(chart.TryGetOfficeSnapshot(out var snapshot));
        Assert.False(snapshot.Layout!.FillRadarSeries);
    }
    [Fact]
    public void OfficeSnapshot_PreservesSurfaceAndGridAppearance() {
        using var document = WordDocument.Create();
        var chart = document.AddChart(OfficeChartType.Line,new OfficeChartData(new[] { "A", "B" }, new[] { new OfficeSeries("Values", new[] { 3d, 4d }) }));
        WordChartXml.Edit(document, chart, space => {
            space.AddChild(new C.ShapeProperties(new DocumentFormat.OpenXml.Drawing.SolidFill(
                new DocumentFormat.OpenXml.Drawing.RgbColorModelHex { Val = "112233" }), new DocumentFormat.OpenXml.Drawing.Outline(new DocumentFormat.OpenXml.Drawing.NoFill())), true);
            var axis = space.GetFirstChild<C.Chart>()!.PlotArea!.GetFirstChild<C.ValueAxis>()!;
            axis.GetFirstChild<C.MajorGridlines>()!.AddChild(new C.ChartShapeProperties(new DocumentFormat.OpenXml.Drawing.Outline(
                new DocumentFormat.OpenXml.Drawing.SolidFill(new DocumentFormat.OpenXml.Drawing.RgbColorModelHex { Val = "445566" }),
                new DocumentFormat.OpenXml.Drawing.PresetDash { Val = DocumentFormat.OpenXml.Drawing.PresetLineDashValues.Dash }) { Width = 25400 }), true);
        });
        Assert.True(chart.TryGetOfficeSnapshot(out var snapshot));
        Assert.Equal(OfficeColor.Parse("#112233"), snapshot.Style.BackgroundColor);
        Assert.False(snapshot.Style.ShowBorder);
        Assert.Equal(OfficeColor.Parse("#445566"), snapshot.Style.ValueGridlineColor);
        Assert.Equal(2D, snapshot.Style.ValueGridlineWidth?.ToPoints());
        Assert.Equal(OfficeStrokeDashStyle.Dash, snapshot.Style.ValueGridlineDashStyle);
        Assert.True(snapshot.Style.ShowValueGridlines);
        var drawing = OfficeChartDrawingRenderer.Render(snapshot);
        Assert.Contains(drawing.Shapes, shape => shape.Shape.FillColor == OfficeColor.Parse("#112233"));
        Assert.Contains(drawing.Shapes, shape => shape.Shape.StrokeColor == OfficeColor.Parse("#445566") && shape.Shape.StrokeDashStyle == OfficeStrokeDashStyle.Dash);
    }

    [Theory]
    [InlineData(OfficeChartType.Line)]
    [InlineData(OfficeChartType.ColumnClustered)]
    [InlineData(OfficeChartType.BarClustered)]
    public void OfficeSnapshot_CategoryGridlinesFollowAllTenCategoryTicks(OfficeChartType kind) {
        using var document = WordDocument.Create();
        string[] categories = Enumerable.Range(1, 10).Select(index => "C" + index).ToArray();
        var chart = document.AddChart(kind,new OfficeChartData(categories,
            new[] { new OfficeSeries("Values", Enumerable.Range(1, 10).Select(index => (double)index)) }));
        WordChartXml.Edit(document, chart, space => space.GetFirstChild<C.Chart>()!.PlotArea!.GetFirstChild<C.CategoryAxis>()!.AddChild(new C.MajorGridlines(new C.ChartShapeProperties(
            new DocumentFormat.OpenXml.Drawing.Outline(new DocumentFormat.OpenXml.Drawing.SolidFill(
                new DocumentFormat.OpenXml.Drawing.RgbColorModelHex { Val = "143C82" })))), true));
        Assert.True(chart.TryGetOfficeSnapshot(out var snapshot));
        var gridlines = OfficeChartDrawingRenderer.Render(snapshot).Shapes
            .Where(shape => shape.Shape.StrokeColor == OfficeColor.Parse("#143C82"))
            .OrderBy(shape => kind == OfficeChartType.BarClustered ? shape.Y : shape.X).ToArray();
        Assert.Equal(11, gridlines.Length);
        double Position(OfficeDrawingShape shape) => kind == OfficeChartType.BarClustered ? shape.Y : shape.X;
        double spacing = Position(gridlines[1]) - Position(gridlines[0]);
        Assert.All(gridlines.Zip(gridlines.Skip(1), (left, right) => Position(right) - Position(left)),
            delta => Assert.Equal(spacing, delta, 6));
    }

    [Fact]
    public void OfficeSnapshot_RejectsUnmappedWordThemeColorSlots() {
        using var document = WordDocument.Create();
        var chart = document.AddChart(OfficeChartType.Line,new OfficeChartData(new[] { "A", "B" },
            new[] { new OfficeSeries("Values", new[] { 1d, 2d }) }));
        Assert.NotNull(WordPartXml.Settings(document)!.GetFirstChild<DocumentFormat.OpenXml.Wordprocessing.ColorSchemeMapping>());
        Assert.True(chart.TryGetOfficeSnapshot(out _));
        WordPartXml.EditSettings(document, settings => settings.GetFirstChild<DocumentFormat.OpenXml.Wordprocessing.ColorSchemeMapping>()!
            .Accent1 = DocumentFormat.OpenXml.Wordprocessing.ColorSchemeIndexValues.Accent2);
        string before = WordChartXml.Read(chart).OuterXml;
        Assert.False(chart.TryGetOfficeSnapshot(out _));
        Assert.Equal(before, WordChartXml.Read(chart).OuterXml);
    }

    [Fact]
    public void OfficeSnapshot_RejectsAnUnqualifiedSurfaceInsteadOfDroppingItsAppearance() {
        using var document = WordDocument.Create();
        var chart = document.AddChart(OfficeChartType.Pie,new OfficeChartData(new[] { "A" }, new[] { new OfficeSeries("Values", new[] { 3d }) }));
        WordChartXml.Edit(document, chart, space => space.AddChild(new C.ShapeProperties(new DocumentFormat.OpenXml.Drawing.GradientFill()), true));
        string before = WordChartXml.Read(chart).OuterXml;
        Assert.False(chart.TryGetOfficeSnapshot(out _));
        Assert.Equal(before, WordChartXml.Read(chart).OuterXml);
    }
    [Fact]
    public void OfficeSnapshot_PreservesReferencedAxisFormatsAndLimitsAfterResize() {
        using var document = WordDocument.Create();
        var chart = document.AddChart(OfficeChartType.Line,new OfficeChartData(new[] { "A", "B" }, new[] { new OfficeSeries("Values", new[] { 3d, 4d }) }));
        WordChartXml.Edit(document, chart, space => {
            var plot = space.GetFirstChild<C.Chart>()!.PlotArea!;
            var axis = plot.GetFirstChild<C.ValueAxis>()!;
            axis.Scaling!.AddChild(new C.MinAxisValue { Val = 0 }, true);
            axis.Scaling.AddChild(new C.MaxAxisValue { Val = 10 }, true);
            axis.NumberingFormat!.FormatCode = "0.00";
            axis.AddChild(new C.MajorUnit { Val = 2 }, true);
        });
        Assert.True(chart.TryGetOfficeSnapshot(out var snapshot));
        var resized = snapshot with { Width = OfficeLength.Points(200), Height = OfficeLength.Points(150) };
        Assert.Same(snapshot.Data, resized.Data);
        Assert.Same(snapshot.Style, resized.Style);
        Assert.Same(snapshot.Layout, resized.Layout);
        Assert.Same(snapshot.RadialLayout, resized.RadialLayout);
        Assert.Equal("0.00", resized.Layout.VerticalAxisNumberFormat);
        Assert.Equal(0, resized.Layout.VerticalAxisMinimum);
        Assert.Equal(10, resized.Layout.VerticalAxisMaximum);
        Assert.Equal(2, resized.Layout.VerticalAxisMajorUnit);
        Assert.Equal(200, resized.Width.ToPoints());
        Assert.Equal(150, resized.Height.ToPoints());
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ImageExport_UsesSharedBubbleAndCombinationData(bool bubble) {
        using var document = WordDocument.Create();
        var data = bubble ? new OfficeChartData(new[] { "1", "2" }, new[] {
            OfficeSeries.CreateBubble("Measured", new[] { 1d, 2d }, new[] { 3d, 4d }, new[] { 5d, 20d }, OfficeColor.Parse("#224466")) }) :
            new OfficeChartData(new[] { "A", "B" }, new[] { new OfficeSeries("Columns", new[] { 100d, 200d }),
                new OfficeSeries("Ratio", new[] { 1d, 2d }) {
                    Color = OfficeColor.Parse("#224466"),
                    ShowMarkers = true,
                    ChartType = OfficeChartType.Line,
                    AxisGroup = OfficeChartAxisGroup.Secondary
                } });
        document.AddChart(bubble ? OfficeChartType.Bubble : OfficeChartType.ColumnClustered, data, new OfficeChartOptions { Title = "Shared projection" });
        var layout = new WordPdfExportOptions { IncludePageNumbers = false };
        var options = new WordImageExportOptions { Format = OfficeImageExportFormat.Svg, LayoutOptions = layout };
        PdfDocumentConversionResult conversion = document.ConvertToPdfWithEvidence(layout);
        Assert.DoesNotContain(conversion.Warnings, warning => warning.Code == "unsupported-chart");
        PdfReadPage pdfPage = Assert.Single(PdfReadDocument.Open(conversion.ToBytes()).Pages);
        var page = document.CreateVisualSnapshot(options);
        Assert.DoesNotContain(page.Diagnostics, diagnostic => diagnostic.Code == "unsupported-chart");
        string text = string.Concat(page.TextSpans.Select(span => span.Text));
        Assert.Contains("Shared projection", text, StringComparison.Ordinal);
        Assert.Contains(bubble ? "Measured" : "Ratio", text, StringComparison.Ordinal);
        Assert.Equal(pdfPage.ToImage(new PdfImageExportOptions { Format = OfficeImageExportFormat.Svg }).Bytes,
            document.ToImage(options).Bytes);
    }
    public static IEnumerable<object[]> SupportedKinds() => WordSharedChartCases.Kinds.Select(kind => new object[] { kind });

    [Theory]
    [MemberData(nameof(SupportedKinds))]
    public void OfficeSnapshot_ReadsAllSharedFamiliesAcrossNativeSaveReopen(OfficeChartType kind) {
        using var document = WordDocument.Create();
        var expected = kind == OfficeChartType.Bubble
            ? OfficeSeries.CreateBubble("Measurements", new[] { 1d, 2d }, new[] { 3d, 4d }, new[] { 5d, 6d }, OfficeColor.Parse("#224466"),
                markerOutlineColor: OfficeColor.Parse("#FF0000"), markerOutlineWidth: global::OfficeIMO.OfficeLength.Points(2))
            : new OfficeSeries("Measurements", new[] { 3d, 4d }) {
                XValues = kind == OfficeChartType.Scatter ? new[] { 1d, 2d } : null,
                Color = OfficeColor.Parse("#224466")
            };
        document.AddChart(kind, new OfficeChartData(new[] { "1", "2" }, new[] { expected }), new OfficeIMO.Word.WordChartOptions { Title = "Measurements" });
        using var bytes = new MemoryStream(); document.Save(bytes); bytes.Position = 0;
        using var reopened = WordDocument.Load(bytes);
        Assert.True(reopened.Charts.Single().TryGetOfficeSnapshot(out var snapshot), kind.ToString());
        Assert.Equal(kind, snapshot.ChartType);
        var actual = snapshot.Data.Series.Single();
        Assert.Equal(expected.Name, actual.Name);
        Assert.Equal(expected.Values, actual.Values);
        Assert.Equal(expected.XValues, actual.XValues);
        Assert.Equal(expected.BubbleSizes, actual.BubbleSizes);
        Assert.Equal(expected.Color, actual.Color);
        if (kind == OfficeChartType.Bubble) {
            Assert.Equal(expected.MarkerOutlineColor, actual.MarkerOutlineColor);
            Assert.Equal(expected.MarkerOutlineWidth, actual.MarkerOutlineWidth);
        }
        Assert.Empty(reopened.ValidateDocument());
    }

    [Fact]
    public void OfficeSnapshot_PreservesCombinationFamiliesAndSecondaryAxisAssignment() {
        using var document = WordDocument.Create();
        var chart = document.AddChart(OfficeChartType.ColumnClustered,new OfficeChartData(new[] { "A", "B" }, new[] {
            new OfficeSeries("Volume", new[] { 100d, 200d }),
            new OfficeSeries("Ratio", new[] { 1d, 2d }) {
                ShowMarkers = true,
                ChartType = OfficeChartType.Line,
                AxisGroup = OfficeChartAxisGroup.Secondary
            } }));
        using var bytes = new MemoryStream(); document.Save(bytes); bytes.Position = 0;
        using var reopened = WordDocument.Load(bytes);
        Assert.True(reopened.Charts.Single().TryGetOfficeSnapshot(out var snapshot));
        Assert.Equal(new[] { OfficeChartType.ColumnClustered, OfficeChartType.Line }, snapshot.Data.Series.Select(series => series.ChartType!.Value));
        Assert.Equal(new[] { OfficeChartAxisGroup.Primary, OfficeChartAxisGroup.Secondary }, snapshot.Data.Series.Select(series => series.AxisGroup));
        Assert.Empty(reopened.ValidateDocument());
    }

    [Fact]
    public void OfficeSnapshot_UsesCategoryLegendIndexesForRadialCharts() {
        using var document = WordDocument.Create();
        var chart = document.AddChart(OfficeChartType.Doughnut,new OfficeChartData(new[] { "A", "B" }, new[] { new OfficeSeries("Status", new[] { 1d, 2d }) }));
        WordChartXml.Edit(document, chart, space => space.GetFirstChild<C.Chart>()!.GetFirstChild<C.Legend>()!.AddChild(
            new C.LegendEntry(new C.Index { Val = 0 }, new C.Delete { Val = true }), true));
        Assert.True(chart.TryGetOfficeSnapshot(out var snapshot));
        Assert.True(snapshot.Data.Series.Single().ShowInLegend);
        Assert.Equal(new[] { 0 }, snapshot.Layout!.HiddenCategoryLegendIndexes);
        var drawing = OfficeChartDrawingRenderer.Render(snapshot);
        Assert.DoesNotContain(drawing.Elements.OfType<OfficeDrawingText>(), text => text.Text == "A");
        Assert.Contains(drawing.Elements.OfType<OfficeDrawingText>(), text => text.Text == "B");
    }
}
