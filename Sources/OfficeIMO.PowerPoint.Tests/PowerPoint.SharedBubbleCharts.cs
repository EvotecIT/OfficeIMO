using System.Xml.Linq;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Drawing.Charts;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using OfficeIMO.Drawing;
using OfficeIMO.Html;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Pdf;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.Html;
using OfficeIMO.PowerPoint.Pdf;
using Xunit;
using A = DocumentFormat.OpenXml.Drawing;
using C = DocumentFormat.OpenXml.Drawing.Charts;
using S = DocumentFormat.OpenXml.Spreadsheet;

namespace OfficeIMO.Tests {
    public class PowerPointSharedBubbleCharts {
        [Fact]
        public void BubbleChart_CreateUpdateReopen_PreservesNativeDataAndWorkbook() {
            string output = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".pptx");
            OfficeChartData initial = CreateBubbleData(
                new[] { 2D, 4D, 6D }, new[] { 10D, 20D, 30D }, new[] { 9D, 25D, 49D },
                new OfficeColor?[] {
                    OfficeColor.Parse("#D62828"),
                    OfficeColor.Parse("#2A9D8F"),
                    OfficeColor.Parse("#F4A261")
                });
            OfficeChartData updated = CreateBubbleData(
                new[] { 3D, 6D, 9D }, new[] { 12D, 24D, 36D }, new[] { 16D, 36D, 64D });
            try {
                using (PowerPointDocument presentation = PowerPointDocument.Create(output)) {
                    PowerPointChart chart = presentation.AddSlide().AddChart(OfficeChartType.Bubble, initial, new OfficeIMO.PowerPoint.PowerPointChartOptions { Left = global::OfficeIMO.OfficeLength.Points(36), Top = global::OfficeIMO.OfficeLength.Points(30), Width = global::OfficeIMO.OfficeLength.Points(420), Height = global::OfficeIMO.OfficeLength.Points(250), AltText = "Portfolio position by return, risk, and investment", IncludeDataSummary = true });

                    Assert.True(chart.TryGetOfficeSnapshot(out OfficeChartSnapshot authored));
                    Assert.Equal(OfficeChartType.Bubble, authored.ChartType);
                    Assert.Equal(new[] { 9D, 25D, 49D },
                        Assert.Single(authored.Data.Series).BubbleSizes);
                    Assert.Equal(OfficeColor.Parse("#2A9D8F"),
                        Assert.Single(authored.Data.Series).PointColors![1]);
                    Assert.Contains("Series\tX\tY\tSize", chart.CreateDataSummary(),
                        StringComparison.Ordinal);
                    Assert.Contains("Portfolio\t6\t30\t49", chart.CreateDataSummary(),
                        StringComparison.Ordinal);

                    chart.SetSeriesFillColor(0, OfficeColor.Parse("123456"))
                        .SetSeriesLineColor(0, OfficeColor.Parse("654321"), width: OfficeLength.Points(2.5D))
                        .DataLabels(showValue: true)
                        .SetSeriesDataLabels(0, showValue: true, numberFormat: "0.0");
                    PowerPointPackageFixture.EditChartSpace(chart, space => {
                        C.BubbleChart authoredBubble = space
                            .GetFirstChild<C.Chart>()!.GetFirstChild<C.PlotArea>()!
                            .GetFirstChild<C.BubbleChart>()!;
                        authoredBubble.GetFirstChild<C.BubbleScale>()!.Val = 145U;
                        authoredBubble.GetFirstChild<C.ShowNegativeBubbles>()!.Val = true;
                        authoredBubble.GetFirstChild<C.SizeRepresents>()!.Val =
                            C.SizeRepresentsValues.Width;
                    });

                    chart.UpdateData(updated);
                    Assert.False(chart.TryGetOfficeSnapshot(out _));
                    chart.DataLabels(showValue: false)
                        .SetSeriesDataLabels(0, showValue: false,
                            numberFormat: "0.0");
                    Assert.True(chart.TryGetOfficeSnapshot(out OfficeChartSnapshot refreshed));
                    Assert.Equal(new[] { 3D, 6D, 9D },
                        Assert.Single(refreshed.Data.Series).XValues);
                    Assert.Equal(new[] { 12D, 24D, 36D },
                        Assert.Single(refreshed.Data.Series).Values);
                    Assert.Equal(new[] { 16D, 36D, 64D },
                        Assert.Single(refreshed.Data.Series).BubbleSizes);
                    Assert.Equal(OfficeColor.Parse("#D62828"),
                        Assert.Single(refreshed.Data.Series).PointColors![0]);
                    Assert.Equal(2.5D,
                        Assert.Single(refreshed.Data.Series).MarkerOutlineWidth?.ToPoints());
                    Assert.Equal(OfficeColor.Parse("#654321"),
                        Assert.Single(refreshed.Data.Series).MarkerOutlineColor);
                    Assert.Equal(145D, refreshed.BubbleScalePercent);
                    Assert.Equal(OfficeChartBubbleSizeMode.Width,
                        refreshed.BubbleSizeMode);
                    Assert.True(chart.TryGetSnapshot(
                        out PowerPointChartSnapshot nativeSnapshot));
                    OfficeChartSnapshot pdfSnapshot =
                        PowerPointPdfConverterExtensions.CreateOfficeChartSnapshot(
                            nativeSnapshot, 420D, 250D,
                            new PowerPointPdfExportOptions());
                    Assert.Equal(145D, pdfSnapshot.BubbleScalePercent);
                    Assert.Equal(OfficeChartBubbleSizeMode.Width,
                        pdfSnapshot.BubbleSizeMode);
                    Assert.Equal(OfficeColor.Parse("#654321"),
                        Assert.Single(pdfSnapshot.Data.Series).MarkerOutlineColor);
                    Assert.Equal(2.5D,
                        Assert.Single(pdfSnapshot.Data.Series).MarkerOutlineWidth?.ToPoints());
                    C.BubbleChart preservedBubble = PowerPointPackageFixture.ReadChartSpace(chart)
                        .GetFirstChild<C.Chart>()!.GetFirstChild<C.PlotArea>()!
                        .GetFirstChild<C.BubbleChart>()!;
                    Assert.Equal(145U,
                        preservedBubble.GetFirstChild<C.BubbleScale>()!.Val!.Value);
                    Assert.True(preservedBubble.GetFirstChild<C.ShowNegativeBubbles>()!
                        .Val!.Value);
                    Assert.Equal(C.SizeRepresentsValues.Width,
                        preservedBubble.GetFirstChild<C.SizeRepresents>()!.Val!.Value);
                    Assert.NotNull(preservedBubble.GetFirstChild<C.DataLabels>());
                    C.BubbleChartSeries preservedSeries =
                        Assert.Single(preservedBubble.Elements<C.BubbleChartSeries>());
                    Assert.NotNull(preservedSeries.GetFirstChild<C.DataLabels>());
                    Assert.Equal("123456", preservedSeries.GetFirstChild<C.ChartShapeProperties>()!
                        .GetFirstChild<DocumentFormat.OpenXml.Drawing.SolidFill>()!
                        .RgbColorModelHex!.Val!.Value);

                    List<OfficeOpenXmlValidationError> validation = presentation.ValidateWithSchema();
                    Assert.True(validation.Count == 0, string.Join(Environment.NewLine,
                        validation.Select(error =>
                            (error.Path ?? string.Empty) + ": " + error.Description)));
                    presentation.Save();
                }

                using (PowerPointDocument reopened = PowerPointDocument.Load(output,
                           new PowerPointLoadOptions {
                               AccessMode = OfficeDocumentAccessMode.ReadOnly
                           })) {
                    PowerPointChart chart = Assert.Single(reopened.Slides[0].Charts);
                    Assert.True(chart.TryGetOfficeSnapshot(out OfficeChartSnapshot snapshot));
                    Assert.Equal(OfficeChartType.Bubble, snapshot.ChartType);
                    OfficeSeries series = Assert.Single(snapshot.Data.Series);
                    Assert.Equal(new[] { 3D, 6D, 9D }, series.XValues);
                    Assert.Equal(new[] { 12D, 24D, 36D }, series.Values);
                    Assert.Equal(new[] { 16D, 36D, 64D }, series.BubbleSizes);
                    Assert.Equal(OfficeColor.Parse("#F4A261"), series.PointColors![2]);
                    Assert.Equal(2.5D, series.MarkerOutlineWidth?.ToPoints());
                    Assert.Equal(OfficeColor.Parse("#654321"), series.MarkerOutlineColor);
                    Assert.Equal(145D, snapshot.BubbleScalePercent);
                    Assert.Equal(OfficeChartBubbleSizeMode.Width,
                        snapshot.BubbleSizeMode);
                }

                using PresentationDocument document = PresentationDocument.Open(output, false);
                ChartPart chartPart = Assert.Single(document.PresentationPart!.SlideParts
                    .SelectMany(slidePart => slidePart.ChartParts));
                C.PlotArea plotArea = chartPart.ChartSpace!.GetFirstChild<C.Chart>()!
                    .GetFirstChild<C.PlotArea>()!;
                C.BubbleChart bubbleChart = Assert.Single(plotArea.Elements<C.BubbleChart>());
                C.BubbleChartSeries nativeSeries =
                    Assert.Single(bubbleChart.Elements<C.BubbleChartSeries>());
                C.BubbleSize bubbleSize = nativeSeries.GetFirstChild<C.BubbleSize>()!;
                Assert.Contains("$C$2:$C$4",
                    bubbleSize.NumberReference!.Formula!.Text,
                    StringComparison.Ordinal);
                Assert.Equal("64", bubbleSize.NumberReference.NumberingCache!
                    .Elements<C.NumericPoint>().Last().NumericValue!.Text);
                Assert.Equal(2, plotArea.Elements<C.ValueAxis>().Count());

                EmbeddedPackagePart package =
                    Assert.Single(chartPart.GetPartsOfType<EmbeddedPackagePart>());
                using SpreadsheetDocument workbook =
                    SpreadsheetDocument.Open(package.GetStream(), false);
                S.Cell sizeCell = workbook.WorkbookPart!.WorksheetParts.Single().Worksheet
                    .Descendants<S.Cell>().Single(cell => cell.CellReference?.Value == "C4");
                Assert.Equal("64", sizeCell.CellValue?.Text);
                Assert.Empty(new OpenXmlValidator().Validate(chartPart));
            } finally {
                if (File.Exists(output)) File.Delete(output);
            }
        }

        [Fact]
        public void BubbleChart_AuthorsSeriesOutlineFromBubbleOptions() {
            using PowerPointDocument presentation =
                PowerPointDocument.Create(new MemoryStream());
            OfficeColor outlineColor = OfficeColor.Parse("#AABBCC");
            var data = new OfficeChartData(new[] { "1" }, new[] {
                OfficeSeries.CreateBubble("Portfolio",
                    new[] { 1D },
                    new[] { 2D },
                    new[] { 4D },
                    color: OfficeColor.Parse("#112233"),
                    markerOutlineColor: outlineColor,
                    markerOutlineWidth: global::OfficeIMO.OfficeLength.Points(1.5D))
            });

            PowerPointChart chart = presentation.AddSlide().AddChart(
                OfficeChartType.Bubble, data);
            C.BubbleChartSeries nativeSeries = PowerPointPackageFixture.ReadChartSpace(chart)
                .Descendants<C.BubbleChartSeries>().Single();
            DocumentFormat.OpenXml.Drawing.Outline outline = nativeSeries
                .GetFirstChild<C.ChartShapeProperties>()!
                .GetFirstChild<DocumentFormat.OpenXml.Drawing.Outline>()!;

            Assert.Equal(19050, outline.Width!.Value);
            Assert.Equal("AABBCC", outline
                .GetFirstChild<DocumentFormat.OpenXml.Drawing.SolidFill>()!
                .RgbColorModelHex!.Val!.Value);
            Assert.True(chart.TryGetOfficeSnapshot(out OfficeChartSnapshot snapshot));
            Assert.Equal(outlineColor,
                Assert.Single(snapshot.Data.Series).MarkerOutlineColor);
        }

        [Fact]
        public void BubbleChart_PreservesAlphaForSeriesPointAndOutlineColors() {
            using PowerPointDocument presentation =
                PowerPointDocument.Create(new MemoryStream());
            OfficeColor seriesColor = OfficeColor.FromRgba(17, 34, 51, 128);
            OfficeColor pointColor = OfficeColor.FromRgba(68, 85, 102, 96);
            OfficeColor outlineColor = OfficeColor.FromRgba(119, 136, 153, 64);
            var data = new OfficeChartData(new[] { "1" }, new[] {
                OfficeSeries.CreateBubble(
                    "Portfolio",
                    new[] { 1D },
                    new[] { 2D },
                    new[] { 4D },
                    seriesColor,
                    new OfficeColor?[] { pointColor },
                    markerOutlineColor: outlineColor)
            });

            PowerPointChart chart = presentation.AddSlide().AddChart(
                OfficeChartType.Bubble, data);
            C.BubbleChartSeries nativeSeries = PowerPointPackageFixture.ReadChartSpace(chart)
                .Descendants<C.BubbleChartSeries>().Single();
            C.ChartShapeProperties seriesProperties =
                nativeSeries.GetFirstChild<C.ChartShapeProperties>()!;
            Assert.Equal(50196, seriesProperties
                .GetFirstChild<DocumentFormat.OpenXml.Drawing.SolidFill>()!
                .RgbColorModelHex!.GetFirstChild<DocumentFormat.OpenXml.Drawing.Alpha>()!
                .Val!.Value);
            Assert.Equal(25098, seriesProperties
                .GetFirstChild<DocumentFormat.OpenXml.Drawing.Outline>()!
                .GetFirstChild<DocumentFormat.OpenXml.Drawing.SolidFill>()!
                .RgbColorModelHex!.GetFirstChild<DocumentFormat.OpenXml.Drawing.Alpha>()!
                .Val!.Value);
            Assert.Equal(37647, nativeSeries.GetFirstChild<C.DataPoint>()!
                .GetFirstChild<C.ChartShapeProperties>()!
                .GetFirstChild<DocumentFormat.OpenXml.Drawing.SolidFill>()!
                .RgbColorModelHex!.GetFirstChild<DocumentFormat.OpenXml.Drawing.Alpha>()!
                .Val!.Value);

            Assert.True(chart.TryGetOfficeSnapshot(out OfficeChartSnapshot snapshot));
            OfficeSeries snapshotSeries = Assert.Single(snapshot.Data.Series);
            Assert.Equal(seriesColor, snapshotSeries.Color);
            Assert.Equal(pointColor, Assert.Single(snapshotSeries.PointColors!));
            Assert.Equal(outlineColor, snapshotSeries.MarkerOutlineColor);
        }

        [Fact]
        public void BubbleChart_PreservesExplicitlyDisabledSeriesOutline() {
            using PowerPointDocument presentation =
                PowerPointDocument.Create(new MemoryStream());
            PowerPointChart chart = presentation.AddSlide().AddChart(
                OfficeChartType.Bubble,
                CreateBubbleData(
                    new[] { 1D },
                    new[] { 2D },
                    new[] { 4D },
                    seriesColor: OfficeColor.Parse("#112233")));
            C.ChartSpace markup = PowerPointPackageFixture.ReadChartSpace(chart);
            C.BubbleChartSeries nativeSeries = markup
                .Descendants<C.BubbleChartSeries>().Single();
            DocumentFormat.OpenXml.Drawing.Outline outline = nativeSeries
                .GetFirstChild<C.ChartShapeProperties>()!
                .GetFirstChild<DocumentFormat.OpenXml.Drawing.Outline>()!;
            outline.RemoveAllChildren<DocumentFormat.OpenXml.Drawing.SolidFill>();
            outline.Append(new DocumentFormat.OpenXml.Drawing.NoFill());

            PowerPointPackageFixture.WriteChartSpace(chart, markup);
            Assert.True(chart.TryGetOfficeSnapshot(out OfficeChartSnapshot snapshot));
            OfficeSeries series = Assert.Single(snapshot.Data.Series);
            Assert.False(series.ShowMarkerOutline);
            OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(snapshot);
            OfficeDrawingShape bubble = Assert.Single(drawing.Shapes, shape =>
                shape.Shape.Kind == OfficeShapeKind.Ellipse &&
                shape.Shape.FillColor == OfficeColor.Parse("#112233"));
            Assert.Null(bubble.Shape.StrokeColor);
            Assert.Equal(0D, bubble.Shape.StrokeWidth);

            chart.SetSeriesLineColor(0, OfficeColor.Parse("445566"), width: OfficeLength.Points(1.25D));
            markup = PowerPointPackageFixture.ReadChartSpace(chart);
            outline = markup.Descendants<C.BubbleChartSeries>().Single()
                .GetFirstChild<C.ChartShapeProperties>()!.GetFirstChild<A.Outline>()!;
            Assert.Null(outline.GetFirstChild<A.NoFill>());
            Assert.Equal("445566", outline.GetFirstChild<A.SolidFill>()!
                .RgbColorModelHex!.Val!.Value);
            Assert.Empty(PowerPointPackageFixture.ValidateChart(chart));

            outline.RemoveAllChildren<A.SolidFill>();
            outline.Append(new A.NoFill());
            PowerPointPackageFixture.WriteChartSpace(chart, markup);
            chart.UpdateData(CreateBubbleData(
                new[] { 2D }, new[] { 3D }, new[] { 5D }));
            outline = PowerPointPackageFixture.ReadChartSpace(chart).Descendants<C.BubbleChartSeries>().Single()
                .GetFirstChild<C.ChartShapeProperties>()!
                .GetFirstChild<A.Outline>()!;
            Assert.Null(outline.GetFirstChild<A.NoFill>());
            Assert.Empty(PowerPointPackageFixture.ValidateChart(chart));
        }

        [Fact]
        public void BubbleChart_PreservesHiddenLegendEntriesAcrossSharedSnapshots() {
            using PowerPointDocument presentation =
                PowerPointDocument.Create(new MemoryStream());
            PowerPointSlide slide = presentation.AddSlide();
            var data = new OfficeChartData(new[] { "1", "2" }, new[] {
                OfficeSeries.CreateBubble(
                    "Hidden Portfolio",
                    new[] { 1D, 2D },
                    new[] { 2D, 4D },
                    new[] { 4D, 9D },
                    showInLegend: false)
            });
            PowerPointChart chart = slide.AddChart(OfficeChartType.Bubble, data, new OfficeIMO.PowerPoint.PowerPointChartOptions { Left = global::OfficeIMO.OfficeLength.Points(30), Top = global::OfficeIMO.OfficeLength.Points(20), Width = global::OfficeIMO.OfficeLength.Points(420), Height = global::OfficeIMO.OfficeLength.Points(250) });
            PowerPointPackageFixture.EditChartSpace(chart, space => {
                C.Delete nativeDelete = space.Descendants<C.LegendEntry>().Single()
                    .GetFirstChild<C.Delete>()!;
                nativeDelete.Val = null;
            });

            Assert.True(chart.TryGetSnapshot(out PowerPointChartSnapshot native));
            Assert.False(Assert.Single(native.Data.Series).ShowInLegend);
            Assert.True(chart.TryGetOfficeSnapshot(out OfficeChartSnapshot shared));
            Assert.False(Assert.Single(shared.Data.Series).ShowInLegend);
            OfficeChartSnapshot pdf =
                PowerPointPdfConverterExtensions.CreateOfficeChartSnapshot(
                    native, 420D, 250D, new PowerPointPdfExportOptions());
            Assert.False(Assert.Single(pdf.Data.Series).ShowInLegend);

            string svg = System.Text.Encoding.UTF8.GetString(
                slide.ToImage(new PowerPointImageExportOptions { Format = OfficeImageExportFormat.Svg }).Bytes);
            Assert.DoesNotContain("Hidden Portfolio", svg, StringComparison.Ordinal);

            string html = presentation.ToHtml(new PowerPointHtmlExportOptions {
                ExportProfile = PowerPointHtmlExportProfile.SemanticSlides
            });
            Assert.Contains("data-officeimo-show-in-legend=\"false\"", html,
                StringComparison.Ordinal);
        }

        [Fact]
        public void BubbleChart_PreservesMissingChartLegendAcrossSharedSnapshots() {
            using PowerPointDocument presentation =
                PowerPointDocument.Create(new MemoryStream());
            PowerPointChart chart = presentation.AddSlide().AddChart(
                OfficeChartType.Bubble,
                CreateBubbleData(
                    new[] { 1D },
                    new[] { 2D },
                    new[] { 4D }));
            PowerPointPackageFixture.EditChartSpace(chart, space => {
                C.Chart nativeChart = space.GetFirstChild<C.Chart>()!;
                nativeChart.GetFirstChild<C.Legend>()!.Remove();
            });

            Assert.True(chart.TryGetOfficeSnapshot(
                out OfficeChartSnapshot snapshot));
            Assert.False(Assert.Single(snapshot.Data.Series).ShowInLegend);
        }

        [Fact]
        public void BubbleChart_PreservesLegendPlacementAndOverlay() {
            using PowerPointDocument presentation =
                PowerPointDocument.Create(new MemoryStream());
            PowerPointChart chart = presentation.AddSlide().AddChart(
                OfficeChartType.Bubble,
                CreateBubbleData(
                    new[] { 1D },
                    new[] { 2D },
                    new[] { 4D }))
                .Legend(OfficeChartLegendPosition.Top, overlay: true);

            Assert.True(chart.TryGetOfficeSnapshot(
                out OfficeChartSnapshot snapshot));
            Assert.Equal(OfficeChartLegendPosition.Top,
                snapshot.Layout.LegendPosition);
            Assert.True(snapshot.Layout.OverlayLegend);

            chart.Legend(OfficeChartLegendPosition.TopRight);
            Assert.False(chart.TryGetOfficeSnapshot(out _));

            chart.Legend(OfficeChartLegendPosition.Top, overlay: true);
            PowerPointPackageFixture.EditChartSpace(chart, space => {
                C.Legend legend = space.GetFirstChild<C.Chart>()!
                    .GetFirstChild<C.Legend>()!;
                C.Layout layout = legend.GetFirstChild<C.Layout>() ??
                    legend.PrependChild(new C.Layout());
                layout.Append(new C.ManualLayout(
                    new C.LayoutTarget { Val = C.LayoutTargetValues.Inner },
                    new C.LeftMode { Val = C.LayoutModeValues.Factor },
                    new C.TopMode { Val = C.LayoutModeValues.Factor },
                    new C.Left { Val = 0.2D },
                    new C.Top { Val = 0.1D }));
            });
            Assert.False(chart.TryGetOfficeSnapshot(out _));

            PowerPointPackageFixture.EditChartSpace(chart, space => space.Descendants<C.ManualLayout>().Single().Remove());
            Assert.True(chart.TryGetOfficeSnapshot(out _));

            chart.LegendTextStyle(
                fontSize: OfficeLength.Points(10D), bold: true,
                color: OfficeColor.Parse("445566"), fontFamily: "Arial");
            Assert.False(chart.TryGetOfficeSnapshot(out _));

            chart.ClearLegendTextStyle();
            Assert.True(chart.TryGetOfficeSnapshot(out _));
        }

        [Fact]
        public void BubbleChart_PreservesAxisTitlesAndNumberFormats() {
            using PowerPointDocument presentation =
                PowerPointDocument.Create(new MemoryStream());
            PowerPointSlide slide = presentation.AddSlide();
            PowerPointChart chart = slide.AddChart(
                    OfficeChartType.Bubble,
                    CreateBubbleData(
                        new[] { 1D, 2D },
                        new[] { 2D, 4D },
                        new[] { 4D, 9D }))
                .Title("Risk and return")
                .ScatterXAxisTitle("Risk")
                .ScatterYAxisTitle("Return")
                .ScatterXAxisNumberFormat("0.0x")
                .ScatterYAxisNumberFormat("0.0y");
            C.ChartSpace markup = PowerPointPackageFixture.ReadChartSpace(chart);
            C.Chart nativeChart = markup.GetFirstChild<C.Chart>()!;
            nativeChart.GetFirstChild<C.Title>()!
                .GetFirstChild<C.Overlay>()!.Val = true;
            C.PlotArea plotArea = nativeChart.GetFirstChild<C.PlotArea>()!;
            C.BubbleChart bubble =
                plotArea.GetFirstChild<C.BubbleChart>()!;
            uint[] axisIds = bubble.Elements<C.AxisId>()
                .Select(axis => axis.Val!.Value).ToArray();
            C.ValueAxis horizontalAxis = plotArea.Elements<C.ValueAxis>()
                .Single(axis => axis.AxisId!.Val!.Value == axisIds[0]);
            C.ValueAxis verticalAxis = plotArea.Elements<C.ValueAxis>()
                .Single(axis => axis.AxisId!.Val!.Value == axisIds[1]);
            horizontalAxis.GetFirstChild<C.MajorTickMark>()!.Val =
                C.TickMarkValues.Outside;
            horizontalAxis.GetFirstChild<C.MinorTickMark>()!.Val =
                C.TickMarkValues.Inside;
            verticalAxis.GetFirstChild<C.MajorTickMark>()!.Val =
                C.TickMarkValues.Cross;
            verticalAxis.GetFirstChild<C.MinorTickMark>()!.Val =
                C.TickMarkValues.Outside;

            PowerPointPackageFixture.WriteChartSpace(chart, markup);
            Assert.True(chart.TryGetOfficeSnapshot(
                out OfficeChartSnapshot snapshot));
            Assert.True(snapshot.Layout.OverlayTitle);
            Assert.Equal("Risk", snapshot.Layout.CategoryAxisTitle);
            Assert.Equal("Return", snapshot.Layout.ValueAxisTitle);
            Assert.Equal("0.0x",
                snapshot.Layout.HorizontalAxisNumberFormat);
            Assert.Equal("0.0y",
                snapshot.Layout.VerticalAxisNumberFormat);
            Assert.Equal(OfficeChartAxisTickMark.Outside,
                snapshot.Layout.HorizontalAxisMajorTickMark);
            Assert.Equal(OfficeChartAxisTickMark.Inside,
                snapshot.Layout.HorizontalAxisMinorTickMark);
            Assert.Equal(OfficeChartAxisTickMark.Cross,
                snapshot.Layout.VerticalAxisMajorTickMark);
            Assert.Equal(OfficeChartAxisTickMark.Outside,
                snapshot.Layout.VerticalAxisMinorTickMark);

            string svg = System.Text.Encoding.UTF8.GetString(
                slide.ToImage(new PowerPointImageExportOptions { Format = OfficeImageExportFormat.Svg }).Bytes);
            Assert.Contains("Risk", svg, StringComparison.Ordinal);
            Assert.Contains("Return", svg, StringComparison.Ordinal);
        }

        [Fact]
        public void BubbleChart_RejectsUnprojectedAxisPresentation() {
            using PowerPointDocument presentation =
                PowerPointDocument.Create(new MemoryStream());
            PowerPointChart chart = presentation.AddSlide().AddChart(
                    OfficeChartType.Bubble,
                    CreateBubbleData(
                        new[] { 1D },
                        new[] { 2D },
                        new[] { 4D }))
                .ScatterXAxisTitle("Risk")
                .ScatterYAxisTitle("Return");
            chart.ScatterXAxisTitleTextStyle(
                fontSize: OfficeLength.Points(11D), bold: true,
                color: OfficeColor.Parse("445566"), fontFamily: "Arial");
            Assert.False(chart.TryGetOfficeSnapshot(out _));
            chart.ClearScatterXAxisTitleTextStyle();
            Assert.True(chart.TryGetOfficeSnapshot(out _));

            chart.ScatterXAxisLabelTextStyle(
                fontSize: OfficeLength.Points(9D), italic: true,
                color: OfficeColor.Parse("778899"), fontFamily: "Calibri");
            Assert.False(chart.TryGetOfficeSnapshot(out _));
            chart.ClearScatterXAxisLabelTextStyle();
            Assert.True(chart.TryGetOfficeSnapshot(out _));

            C.ChartSpace markup = PowerPointPackageFixture.ReadChartSpace(chart);
            C.PlotArea plotArea = markup.GetFirstChild<C.Chart>()!
                .GetFirstChild<C.PlotArea>()!;
            C.BubbleChart bubble =
                plotArea.GetFirstChild<C.BubbleChart>()!;
            uint[] axisIds = bubble.Elements<C.AxisId>()
                .Select(axis => axis.Val!.Value).ToArray();
            C.ValueAxis horizontal = plotArea.Elements<C.ValueAxis>()
                .Single(axis => axis.AxisId!.Val!.Value == axisIds[0]);

            C.Title axisTitle = horizontal.GetFirstChild<C.Title>()!;
            C.Layout titleLayout =
                axisTitle.GetFirstChild<C.Layout>()!;
            titleLayout.Append(new C.ManualLayout(
                new C.LeftMode { Val = C.LayoutModeValues.Factor },
                new C.Left { Val = 0.15D }));
            PowerPointPackageFixture.WriteChartSpace(chart, markup);
            Assert.False(chart.TryGetOfficeSnapshot(out _));
            titleLayout.GetFirstChild<C.ManualLayout>()!.Remove();
            PowerPointPackageFixture.WriteChartSpace(chart, markup);
            Assert.True(chart.TryGetOfficeSnapshot(out _));

            horizontal.AddChild(
                new C.ChartShapeProperties(
                    new A.Outline(
                        new A.SolidFill(
                            new A.RgbColorModelHex {
                                Val = "AABBCC"
                            }))), true);
            PowerPointPackageFixture.WriteChartSpace(chart, markup);
            Assert.True(chart.TryGetOfficeSnapshot(out OfficeChartSnapshot paintedAxis));
            Assert.Equal(OfficeColor.Parse("#AABBCC"), paintedAxis.Style.CategoryAxisColor);
        }

        [Fact]
        public void BubbleChart_MaterializesDefaultColorsAndGridlineFidelity() {
            using PowerPointDocument presentation =
                PowerPointDocument.Create(new MemoryStream());
            PowerPointChart chart = presentation.AddSlide().AddChart(
                OfficeChartType.Bubble,
                CreateBubbleData(
                    new[] { 1D },
                    new[] { 2D },
                    new[] { 4D }));
            C.ChartSpace markup = PowerPointPackageFixture.ReadChartSpace(chart);
            C.PlotArea plotArea = markup.GetFirstChild<C.Chart>()!
                .GetFirstChild<C.PlotArea>()!;
            C.BubbleChart nativeChart =
                plotArea.GetFirstChild<C.BubbleChart>()!;
            C.BubbleChartSeries nativeSeries =
                nativeChart.Elements<C.BubbleChartSeries>().Single();
            OfficeColor defaultColor =
                OfficeChartStyle.Default.GetSeriesColor(0);

            Assert.Equal(defaultColor,
                OfficeOpenXmlThemeColorResolver.ResolveColor(
                    PowerPointPackageFixture.ReadNode(nativeSeries.GetFirstChild<C.ChartShapeProperties>()!
                        .GetFirstChild<A.SolidFill>()), colorScheme: default));

            uint[] axisIds = nativeChart.Elements<C.AxisId>()
                .Select(axis => axis.Val!.Value).ToArray();
            C.ValueAxis horizontalAxis = plotArea.Elements<C.ValueAxis>()
                .Single(axis => axis.AxisId!.Val!.Value == axisIds[0]);
            C.ValueAxis verticalAxis = plotArea.Elements<C.ValueAxis>()
                .Single(axis => axis.AxisId!.Val!.Value == axisIds[1]);
            Assert.Null(horizontalAxis.GetFirstChild<C.MajorGridlines>());
            C.MajorGridlines majorGridlines =
                verticalAxis.GetFirstChild<C.MajorGridlines>()!;
            A.Outline gridlineOutline = majorGridlines
                .GetFirstChild<C.ChartShapeProperties>()!
                .GetFirstChild<A.Outline>()!;
            Assert.Equal(global::OfficeIMO.OfficeLength.Points(0.5D).ToEmus(),
                gridlineOutline.Width!.Value);
            Assert.Equal(OfficeChartStyle.Default.GridlineColor,
                OfficeOpenXmlThemeColorResolver.ResolveColor(
                    PowerPointPackageFixture.ReadNode(gridlineOutline.GetFirstChild<A.SolidFill>()),
                    colorScheme: default));

            Assert.True(chart.TryGetOfficeSnapshot(
                out OfficeChartSnapshot snapshot));
            Assert.Equal(defaultColor,
                Assert.Single(snapshot.Data.Series).Color);

            horizontalAxis.AddChild(new C.MajorGridlines(), true);
            PowerPointPackageFixture.WriteChartSpace(chart, markup);
            Assert.False(chart.TryGetOfficeSnapshot(out _));
            horizontalAxis.GetFirstChild<C.MajorGridlines>()!.Remove();

            gridlineOutline.Width = checked((int)global::OfficeIMO.OfficeLength.Points(1D).ToEmus());
            PowerPointPackageFixture.WriteChartSpace(chart, markup);
            Assert.True(chart.TryGetOfficeSnapshot(out OfficeChartSnapshot widerGrid));
            Assert.Equal(1D, widerGrid.Style.ValueGridlineWidth?.ToPoints());
            gridlineOutline.Width =
                checked((int)global::OfficeIMO.OfficeLength.Points(0.5D).ToEmus());
            PowerPointPackageFixture.WriteChartSpace(chart, markup);
            Assert.True(chart.TryGetOfficeSnapshot(out _));

            nativeSeries.GetFirstChild<C.ChartShapeProperties>()!
                .RemoveAllChildren<A.SolidFill>();
            PowerPointPackageFixture.WriteChartSpace(chart, markup);
            Assert.False(chart.TryGetOfficeSnapshot(out _));
        }

        [Fact]
        public void BubbleChart_RejectsNonDefaultAxisPositions() {
            using PowerPointDocument presentation =
                PowerPointDocument.Create(new MemoryStream());
            PowerPointChart chart = presentation.AddSlide().AddChart(
                OfficeChartType.Bubble,
                CreateBubbleData(
                    new[] { 1D },
                    new[] { 2D },
                    new[] { 4D }));
            C.ChartSpace markup = PowerPointPackageFixture.ReadChartSpace(chart);
            C.PlotArea plotArea = markup.GetFirstChild<C.Chart>()!
                .GetFirstChild<C.PlotArea>()!;
            C.BubbleChart nativeChart =
                plotArea.GetFirstChild<C.BubbleChart>()!;
            uint[] axisIds = nativeChart.Elements<C.AxisId>()
                .Select(axis => axis.Val!.Value).ToArray();
            C.ValueAxis horizontal = plotArea.Elements<C.ValueAxis>()
                .Single(axis => axis.AxisId!.Val!.Value == axisIds[0]);
            C.ValueAxis vertical = plotArea.Elements<C.ValueAxis>()
                .Single(axis => axis.AxisId!.Val!.Value == axisIds[1]);

            horizontal.AxisPosition!.Val = C.AxisPositionValues.Top;
            PowerPointPackageFixture.WriteChartSpace(chart, markup);
            Assert.False(chart.TryGetOfficeSnapshot(out _));

            horizontal.AxisPosition.Val = C.AxisPositionValues.Bottom;
            PowerPointPackageFixture.WriteChartSpace(chart, markup);
            Assert.True(chart.TryGetOfficeSnapshot(out _));

            vertical.AxisPosition!.Val = C.AxisPositionValues.Right;
            PowerPointPackageFixture.WriteChartSpace(chart, markup);
            Assert.False(chart.TryGetOfficeSnapshot(out _));
        }

        [Fact]
        public void BubbleChart_RejectsManualPlotLayoutAndAreaStyles() {
            using PowerPointDocument presentation =
                PowerPointDocument.Create(new MemoryStream());
            PowerPointChart chart = presentation.AddSlide().AddChart(
                OfficeChartType.Bubble,
                CreateBubbleData(
                    new[] { 1D },
                    new[] { 2D },
                    new[] { 4D }));
            C.ChartSpace markup = PowerPointPackageFixture.ReadChartSpace(chart);
            C.Chart nativeChart = markup.GetFirstChild<C.Chart>()!;
            C.Title title = nativeChart.GetFirstChild<C.Title>() ??
                nativeChart.PrependChild(new C.Title());
            C.Layout titleLayout = title.GetFirstChild<C.Layout>() ??
                title.AppendChild(new C.Layout());
            C.ManualLayout titleManualLayout = titleLayout.AppendChild(
                new C.ManualLayout(
                    new C.LeftMode { Val = C.LayoutModeValues.Factor },
                    new C.Left { Val = 0.2D }));
            PowerPointPackageFixture.WriteChartSpace(chart, markup);
            Assert.False(chart.TryGetOfficeSnapshot(out _));

            titleManualLayout.Remove();
            PowerPointPackageFixture.WriteChartSpace(chart, markup);
            Assert.True(chart.TryGetOfficeSnapshot(out _));

            chart.Title("Styled title")
                .TitleTextStyle(
                    fontSize: OfficeLength.Points(14D), bold: true,
                    color: OfficeColor.Parse("445566"), fontFamily: "Arial");
            Assert.True(chart.TryGetOfficeSnapshot(out OfficeChartSnapshot styledTitle));
            Assert.Equal(14D, styledTitle.Style.TitleFontSize.ToPoints());
            Assert.Equal("Arial", styledTitle.Style.TitleFontFamily);
            Assert.Equal(OfficeColor.Parse("#445566"), styledTitle.Style.TitleColor);
            Assert.Equal(OfficeFontStyle.Bold, styledTitle.Style.TitleFontStyle);
            chart.ClearTitleTextStyle();
            Assert.True(chart.TryGetOfficeSnapshot(out _));

            markup = PowerPointPackageFixture.ReadChartSpace(chart);
            C.Layout layout = markup.GetFirstChild<C.Chart>()!.PlotArea!.GetFirstChild<C.Layout>()!;
            C.ManualLayout manualLayout = layout.AppendChild(
                new C.ManualLayout(
                    new C.LayoutTarget {
                        Val = C.LayoutTargetValues.Inner
                    },
                    new C.LeftMode { Val = C.LayoutModeValues.Factor },
                    new C.TopMode { Val = C.LayoutModeValues.Factor },
                    new C.Left { Val = 0.1D },
                    new C.Top { Val = 0.1D }));
            PowerPointPackageFixture.WriteChartSpace(chart, markup);
            Assert.False(chart.TryGetOfficeSnapshot(out _));

            manualLayout.Remove();
            PowerPointPackageFixture.WriteChartSpace(chart, markup);
            Assert.True(chart.TryGetOfficeSnapshot(out _));

            chart.ChartAreaStyle(fillColor: OfficeColor.Parse("112233"));
            Assert.False(chart.TryGetOfficeSnapshot(out _));

            markup = PowerPointPackageFixture.ReadChartSpace(chart);
            markup.GetFirstChild<C.ShapeProperties>()!.Remove();
            PowerPointPackageFixture.WriteChartSpace(chart, markup);
            Assert.True(chart.TryGetOfficeSnapshot(out _));

            chart.PlotAreaStyle(
                fillColor: OfficeColor.Parse("445566"), lineColor: OfficeColor.Parse("778899"),
                lineWidth: OfficeLength.Points(1.5D));
            Assert.False(chart.TryGetOfficeSnapshot(out _));
        }

        [Fact]
        public void BubbleChart_RejectsMixedSnapshotsThatWouldDropBubbleSeries() {
            using PowerPointDocument presentation =
                PowerPointDocument.Create(new MemoryStream());
            PowerPointSlide slide = presentation.AddSlide();
            PowerPointChart bubble = slide.AddChart(
                OfficeChartType.Bubble,
                CreateBubbleData(
                    new[] { 1D, 2D },
                    new[] { 2D, 4D },
                    new[] { 4D, 9D }));
            OfficeChartData categoryData = new(
                new[] { "A", "B" },
                new[] { new OfficeSeries("Values", new[] { 1D, 2D }) });
            slide.AddChart(OfficeChartType.ColumnClustered, categoryData);
            // This chart supplies source XML for the mixed-snapshot rejection, not automatic layout.
            slide.AddChart(OfficeChartType.Line, categoryData, new PowerPointChartOptions {
                Left = OfficeLength.Points(20), Top = OfficeLength.Points(20),
                Width = OfficeLength.Points(300), Height = OfficeLength.Points(200)
            });

            C.ChartSpace[] chartSpaces = slide.Charts.Select(PowerPointPackageFixture.ReadChartSpace).ToArray();
            C.PlotArea bubblePlot = chartSpaces[0]
                .GetFirstChild<C.Chart>()!.GetFirstChild<C.PlotArea>()!;
            C.PlotArea columnPlot = chartSpaces[1]
                .GetFirstChild<C.Chart>()!.GetFirstChild<C.PlotArea>()!;
            C.PlotArea linePlot = chartSpaces[2]
                .GetFirstChild<C.Chart>()!.GetFirstChild<C.PlotArea>()!;
            C.StockChart stockChart = bubblePlot.InsertBefore(
                new C.StockChart(),
                bubblePlot.GetFirstChild<C.ValueAxis>())!;
            PowerPointPackageFixture.WriteChartSpace(bubble, chartSpaces[0]);
            Assert.False(bubble.TryGetOfficeSnapshot(out _));
            stockChart.Remove();

            bubblePlot.InsertBefore(
                columnPlot.GetFirstChild<C.BarChart>()!.CloneNode(true),
                bubblePlot.GetFirstChild<C.ValueAxis>());
            bubblePlot.InsertBefore(
                linePlot.GetFirstChild<C.LineChart>()!.CloneNode(true),
                bubblePlot.GetFirstChild<C.ValueAxis>());

            PowerPointPackageFixture.WriteChartSpace(bubble, chartSpaces[0]);
            Assert.False(bubble.TryGetOfficeSnapshot(out _));
        }

        [Fact]
        public void BubbleChart_DrivesPngSvgHtmlAndPdfWithoutFallbackDiagnostics() {
            using var stream = new MemoryStream();
            using PowerPointDocument presentation = PowerPointDocument.Create(stream);
            presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(480),OfficeIMO.OfficeLength.Points(300));
            PowerPointSlide slide = presentation.AddSlide();
            slide.AddChart(OfficeChartType.Bubble, CreateBubbleData(
                    new[] { 1D, 2D, 3D },
                    new[] { 2D, 5D, 4D },
                    new[] { 4D, 25D, 9D },
                    new OfficeColor?[] {
                        OfficeColor.Parse("#D62828"),
                        OfficeColor.Parse("#2A9D8F"),
                        OfficeColor.Parse("#F4A261")
                    }), new OfficeIMO.PowerPoint.PowerPointChartOptions { Left = global::OfficeIMO.OfficeLength.Points(30), Top = global::OfficeIMO.OfficeLength.Points(20), Width = global::OfficeIMO.OfficeLength.Points(420), Height = global::OfficeIMO.OfficeLength.Points(250) });

            OfficeImageExportResult png = slide.ToImage();
            OfficeImageExportResult svg = slide.ToImage(new PowerPointImageExportOptions { Format = OfficeImageExportFormat.Svg });
            string svgText = System.Text.Encoding.UTF8.GetString(svg.Bytes);
            Assert.True(png.Bytes.Length > 100);
            XElement[] paintedElements = XDocument.Parse(svgText).Descendants()
                .Where(element => element.Attribute("fill") != null).ToArray();
            foreach (string color in new[] { "#D62828", "#2A9D8F", "#F4A261" }) {
                Assert.Contains(paintedElements, element => string.Equals(
                    element.Attribute("fill")!.Value, color, StringComparison.OrdinalIgnoreCase));
            }
            Assert.DoesNotContain(png.Diagnostics,
                diagnostic => diagnostic.Severity == OfficeDiagnosticSeverity.Error);
            Assert.DoesNotContain(svg.Diagnostics,
                diagnostic => diagnostic.Severity == OfficeDiagnosticSeverity.Error);

            string htmlResult = presentation.ToHtml(new PowerPointHtmlExportOptions {
                ExportProfile = PowerPointHtmlExportProfile.VisualReview
            }, out OfficeConversionReport htmlResultReport);
            string html = htmlResult;
            PdfDocumentConversionResult pdfResult = presentation.ConvertToPdfWithEvidence();
            byte[] pdf = pdfResult.ToBytes();
            // HTML can wrap or reserialize the SVG; all three authored point colors must still be painted.
            foreach (string color in new[] { "#D62828", "#2A9D8F", "#F4A261" }) {
                Assert.Contains("fill=\"" + color + "\"", html, StringComparison.OrdinalIgnoreCase);
            }
            var page = PdfReadDocument.Open(pdf).Pages[0];
            Assert.True(OfficePngReader.TryDecode(png.Bytes, out OfficeRasterImage? nativeImage));
            Assert.True(OfficePngReader.TryDecode(page.ToImage(new PdfImageExportOptions()).Bytes, out OfficeRasterImage? pdfImage));
            Assert.Equal(nativeImage!.Width, pdfImage!.Width);
            Assert.Equal(nativeImage.Height, pdfImage.Height);
            string pdfSvg = System.Text.Encoding.UTF8.GetString(page.ToImage(new PdfImageExportOptions { Format = OfficeImageExportFormat.Svg }).Bytes);
            XElement[] pdfPaint = XDocument.Parse(pdfSvg).Descendants().Where(element => element.Attribute("fill") != null).ToArray();
            foreach (string color in new[] { "#D62828", "#2A9D8F", "#F4A261" }) {
                Assert.Contains(pdfPaint, element => string.Equals(element.Attribute("fill")!.Value, color, StringComparison.OrdinalIgnoreCase));
                RequirePaintedColor(nativeImage!, OfficeColor.Parse(color));
                RequirePaintedColor(pdfImage!, OfficeColor.Parse(color));
            }
            static void RequirePaintedColor(OfficeRasterImage image, OfficeColor expected) {
                int count = 0;
                for (int y = 0; y < image.Height; y++)
                    for (int x = 0; x < image.Width; x++) {
                        OfficeColor pixel = image.GetPixel(x, y);
                        if (Math.Abs(pixel.R - expected.R) <= 2 && Math.Abs(pixel.G - expected.G) <= 2 && Math.Abs(pixel.B - expected.B) <= 2) count++;
                    }
                Assert.True(count > 8, "Each authored bubble color must remain visible in raster output.");
            }
            Assert.DoesNotContain(htmlResultReport.Diagnostics,
                diagnostic => diagnostic.Severity == OfficeDiagnosticSeverity.Error);
            Assert.DoesNotContain(pdfResult.Warnings,
                warning => warning.Code == "snapshot-selective-fallback");
            Assert.DoesNotContain(pdfResult.Warnings,
                warning => warning.Code == "unsupported-chart");
            Assert.True(pdf.Length > 500);
        }

        [Fact]
        public void BubbleChart_ZeroSizesRemainInvisibleInSharedRendering() {
            using PowerPointDocument presentation =
                PowerPointDocument.Create(new MemoryStream());
            PowerPointSlide slide = presentation.AddSlide();
            slide.AddChart(OfficeChartType.Bubble, CreateBubbleData(
                    new[] { 1D, 2D },
                    new[] { 2D, 4D },
                    new[] { 0D, 9D },
                    new OfficeColor?[] {
                        OfficeColor.Parse("#D62828"),
                        OfficeColor.Parse("#2A9D8F")
                    }), new OfficeIMO.PowerPoint.PowerPointChartOptions { Left = global::OfficeIMO.OfficeLength.Points(30), Top = global::OfficeIMO.OfficeLength.Points(20), Width = global::OfficeIMO.OfficeLength.Points(420), Height = global::OfficeIMO.OfficeLength.Points(250) });

            string svg = System.Text.Encoding.UTF8.GetString(
                slide.ToImage(new PowerPointImageExportOptions { Format = OfficeImageExportFormat.Svg }).Bytes);

            // Inspect painted colors, independent of whether circles are encoded as ellipses or paths.
            XElement[] paintedElements = XDocument.Parse(svg).Descendants()
                .Where(element => element.Attribute("fill") != null).ToArray();
            Assert.DoesNotContain(paintedElements, element => string.Equals(
                element.Attribute("fill")!.Value, "#D62828", StringComparison.OrdinalIgnoreCase));
            Assert.Single(paintedElements, element => string.Equals(
                element.Attribute("fill")!.Value, "#2A9D8F", StringComparison.OrdinalIgnoreCase));
        }

        [Fact]
        public void BubbleChart_RejectsMissingOrInvalidSizesBeforeMutatingSlide() {
            Assert.Throws<ArgumentNullException>(() =>
                OfficeSeries.CreateBubble("Invalid",
                    null!, new[] { 2D }, new[] { 5D }));
            Assert.Throws<ArgumentNullException>(() =>
                OfficeSeries.CreateBubble("Invalid",
                    new[] { 1D }, null!, new[] { 5D }));
            Assert.Throws<ArgumentNullException>(() =>
                OfficeSeries.CreateBubble("Invalid",
                    new[] { 1D }, new[] { 2D }, null!));
            Assert.Throws<ArgumentException>(() => OfficeSeries.CreateBubble("Invalid",
                new[] { 1D, 2D }, new[] { 2D, 3D }, new[] { 5D }));
            Assert.Throws<ArgumentOutOfRangeException>(() => OfficeSeries.CreateBubble("Invalid",
                new[] { double.NaN }, new[] { 2D }, new[] { 1D }));
            Assert.Throws<ArgumentOutOfRangeException>(() => OfficeSeries.CreateBubble("Invalid",
                new[] { 1D }, new[] { double.PositiveInfinity }, new[] { 1D }));

            using PowerPointDocument presentation =
                PowerPointDocument.Create(new MemoryStream());
            PowerPointSlide slide = presentation.AddSlide();
            var missingSizes = new OfficeChartData(new[] { "1", "2" }, new[] {
                new OfficeSeries("Incomplete", new[] { 3D, 4D }) { XValues = new[] { 1D, 2D } }
            });
            Assert.Throws<ArgumentException>(() =>
                slide.AddChart(OfficeChartType.Bubble, missingSizes));
            Assert.Throws<ArgumentOutOfRangeException>(() =>
                slide.AddChart(OfficeChartType.Bubble, CreateBubbleData(new[] { 1D }, new[] { 2D }, new[] { -1D })));
            Assert.Empty(slide.Charts);

            PowerPointChart imported = slide.AddChart(OfficeChartType.Bubble,
                CreateBubbleData(new[] { 1D }, new[] { 2D }, new[] { 4D }));
            PowerPointPackageFixture.EditChartSpace(imported, space => {
                C.BubbleSize bubbleSize = space
                    .Descendants<C.BubbleSize>().Single();
                bubbleSize.NumberReference!.NumberingCache!.Elements<C.NumericPoint>()
                    .Single().NumericValue!.Text = "-4";
            });
            Assert.False(imported.TryGetOfficeSnapshot(out _));
        }

        [Fact]
        public void BubbleChart_RejectsWorkbookColumnOverflowBeforeMutatingSlide() {
            OfficeSeries[] series = Enumerable.Range(1, 5_462)
                .Select(index => OfficeSeries.CreateBubble(
                    "Series " + index,
                    new[] { 1D },
                    new[] { 2D },
                    new[] { 4D }))
                .ToArray();
            var data = new OfficeChartData(new[] { "1" }, series);
            using PowerPointDocument presentation =
                PowerPointDocument.Create(new MemoryStream());
            PowerPointSlide slide = presentation.AddSlide();

            Assert.Throws<ArgumentException>(() =>
                slide.AddChart(OfficeChartType.Bubble, data));
            Assert.Empty(slide.Charts);
        }

        [Fact]
        public void BubbleChart_RejectsSharedSnapshotPointOverflow() {
            PowerPointUtils.ValidateBubbleWorkbookDimensions(
                seriesCount: 1,
                maximumPoints: 100_000,
                totalPoints: 100_000);

            Assert.Throws<ArgumentException>(() =>
                PowerPointUtils.ValidateBubbleWorkbookDimensions(
                    seriesCount: 1,
                    maximumPoints: 100_001,
                    totalPoints: 100_001));
        }

        [Fact]
        public void BubbleChart_RejectsAggregatePointOverflowBeforeMutatingSlide() {
            double[] values = Enumerable.Repeat(1D, 50_001).ToArray();
            var data = new OfficeChartData(
                new[] { "1" },
                new[] {
                    OfficeSeries.CreateBubble(
                        "First", values, values, values),
                    OfficeSeries.CreateBubble(
                        "Second", values, values, values)
                });
            using PowerPointDocument presentation =
                PowerPointDocument.Create(new MemoryStream());
            PowerPointSlide slide = presentation.AddSlide();

            ArgumentException exception = Assert.Throws<ArgumentException>(() =>
                slide.AddChart(OfficeChartType.Bubble, data));

            Assert.Contains("total point limit", exception.Message,
                StringComparison.Ordinal);
            Assert.Empty(slide.Charts);
        }

        [Fact]
        public void BubbleChart_WorkbookWritesOnlyExistingUnevenSeriesPoints() {
            double[] longValues = Enumerable.Range(1, 500)
                .Select(value => (double)value).ToArray();
            OfficeSeries[] series = new[] {
                OfficeSeries.CreateBubble(
                    "Long", longValues, longValues, longValues)
            }.Concat(Enumerable.Range(1, 100).Select(index =>
                OfficeSeries.CreateBubble(
                    "Short " + index,
                    new[] { 1D },
                    new[] { 2D },
                    new[] { 3D }))).ToArray();
            var data = new OfficeChartData(
                longValues.Select(value => value.ToString(
                    System.Globalization.CultureInfo.InvariantCulture)),
                series);

            using var stream = new MemoryStream(
                PowerPointUtils.BuildBubbleChartWorkbook(data));
            using SpreadsheetDocument workbook =
                SpreadsheetDocument.Open(stream, false);
            S.SheetData sheetData = workbook.WorkbookPart!.WorksheetParts
                .Single().Worksheet.GetFirstChild<S.SheetData>()!;

            Assert.Equal(501, sheetData.Elements<S.Row>().Count());
            Assert.Equal(303 + 3 * (500 + 100),
                sheetData.Descendants<S.Cell>().Count());
        }

        [Fact]
        public void BubbleChart_RejectsWorkbookRowOverflow() {
            ArgumentException exception = Assert.Throws<ArgumentException>(() =>
                PowerPointUtils.ValidateBubbleWorkbookDimensions(
                    seriesCount: 1,
                    maximumPoints: 1_048_576,
                    totalPoints: 1_048_576));

            Assert.Contains("worksheet row limit", exception.Message,
                StringComparison.Ordinal);
        }

        [Fact]
        public void BubbleChart_RejectsMismatchedImportedCaches() {
            using PowerPointDocument presentation =
                PowerPointDocument.Create(new MemoryStream());
            PowerPointChart chart = presentation.AddSlide().AddChart(
                OfficeChartType.Bubble,
                CreateBubbleData(
                    new[] { 1D, 2D, 3D },
                    new[] { 2D, 4D, 6D },
                    new[] { 4D, 9D, 16D }));
            PowerPointPackageFixture.EditChartSpace(chart, space => {
                C.NumberingCache sizeCache = space.Descendants<C.BubbleSize>().Single()
                    .NumberReference!.NumberingCache!;
                sizeCache.Elements<C.NumericPoint>().Last().Remove();
                sizeCache.PointCount!.Val = 2U;
            });

            Assert.False(chart.TryGetOfficeSnapshot(out _));
        }

        [Fact]
        public void BubbleChart_RejectsMalformedImportedSizeCaches() {
            foreach (string malformed in new[] { "NaN", "Infinity", "not-a-number" }) {
                using PowerPointDocument presentation =
                    PowerPointDocument.Create(new MemoryStream());
                PowerPointChart chart = presentation.AddSlide().AddChart(
                    OfficeChartType.Bubble,
                    CreateBubbleData(
                        new[] { 1D },
                        new[] { 2D },
                        new[] { 4D }));
                PowerPointPackageFixture.EditChartSpace(chart, space => {
                    C.NumericPoint point = space.Descendants<C.BubbleSize>().Single()
                        .NumberReference!.NumberingCache!.Elements<C.NumericPoint>().Single();
                    point.NumericValue!.Text = malformed;
                });

                Assert.False(chart.TryGetOfficeSnapshot(out _));
            }
        }

        [Fact]
        public void BubbleChart_RejectsEnabledInvertIfNegativeForNegativeValues() {
            using PowerPointDocument presentation =
                PowerPointDocument.Create(new MemoryStream());
            PowerPointChart chart = presentation.AddSlide().AddChart(
                OfficeChartType.Bubble,
                CreateBubbleData(
                    new[] { 1D },
                    new[] { 2D },
                    new[] { 4D }));
            C.ChartSpace markup = PowerPointPackageFixture.ReadChartSpace(chart);
            C.BubbleChartSeries nativeSeries = markup
                .Descendants<C.BubbleChartSeries>().Single();
            nativeSeries.GetFirstChild<C.YValues>()!.NumberReference!
                .NumberingCache!.Elements<C.NumericPoint>().Single()
                .NumericValue!.Text = "-2";
            C.InvertIfNegative invertIfNegative = nativeSeries.InsertBefore(
                new C.InvertIfNegative(),
                nativeSeries.GetFirstChild<C.XValues>())!;

            invertIfNegative.Val = true;
            PowerPointPackageFixture.WriteChartSpace(chart, markup);
            Assert.False(chart.TryGetOfficeSnapshot(out _));

            invertIfNegative.Val = null;
            PowerPointPackageFixture.WriteChartSpace(chart, markup);
            Assert.False(chart.TryGetOfficeSnapshot(out _));

            invertIfNegative.Val = false;
            PowerPointPackageFixture.WriteChartSpace(chart, markup);
            Assert.True(chart.TryGetOfficeSnapshot(out _));
        }

        [Fact]
        public void BubbleChart_RejectsEnabledThreeDimensionalRendering() {
            using PowerPointDocument presentation =
                PowerPointDocument.Create(new MemoryStream());
            PowerPointChart chart = presentation.AddSlide().AddChart(
                OfficeChartType.Bubble,
                CreateBubbleData(
                    new[] { 1D },
                    new[] { 2D },
                    new[] { 4D }));
            C.ChartSpace markup = PowerPointPackageFixture.ReadChartSpace(chart);
            C.BubbleChart nativeChart = markup.Descendants<C.BubbleChart>().Single();
            C.BubbleChartSeries nativeSeries =
                nativeChart.Elements<C.BubbleChartSeries>().Single();

            nativeChart.GetFirstChild<C.Bubble3D>()!.Val = true;
            PowerPointPackageFixture.WriteChartSpace(chart, markup);
            Assert.False(chart.TryGetOfficeSnapshot(out _));

            nativeChart.GetFirstChild<C.Bubble3D>()!.Val = false;
            nativeSeries.GetFirstChild<C.Bubble3D>()!.Val = true;
            PowerPointPackageFixture.WriteChartSpace(chart, markup);
            Assert.False(chart.TryGetOfficeSnapshot(out _));

            nativeSeries.GetFirstChild<C.Bubble3D>()!.Val = false;
            PowerPointPackageFixture.WriteChartSpace(chart, markup);
            Assert.True(chart.TryGetOfficeSnapshot(out _));

            nativeSeries.GetFirstChild<C.Bubble3D>()!.Val = null;
            PowerPointPackageFixture.WriteChartSpace(chart, markup);
            Assert.False(chart.TryGetOfficeSnapshot(out _));

            nativeSeries.GetFirstChild<C.Bubble3D>()!.Val = false;
            C.DataPoint point = nativeSeries.PrependChild(new C.DataPoint(
                new C.Index { Val = 0U },
                new C.Bubble3D()));
            PowerPointPackageFixture.WriteChartSpace(chart, markup);
            Assert.False(chart.TryGetOfficeSnapshot(out _));

            point.GetFirstChild<C.Bubble3D>()!.Val = false;
            PowerPointPackageFixture.WriteChartSpace(chart, markup);
            Assert.True(chart.TryGetOfficeSnapshot(out _));
        }

        [Fact]
        public void BubbleChart_RejectsUnsupportedValueAxisScaling() {
            using PowerPointDocument presentation =
                PowerPointDocument.Create(new MemoryStream());
            PowerPointChart chart = presentation.AddSlide().AddChart(
                OfficeChartType.Bubble,
                CreateBubbleData(
                    new[] { 1D },
                    new[] { 2D },
                    new[] { 4D }));
            C.ChartSpace markup = PowerPointPackageFixture.ReadChartSpace(chart);
            C.PlotArea plotArea = markup.GetFirstChild<C.Chart>()!
                .GetFirstChild<C.PlotArea>()!;

            foreach (C.ValueAxis axis in plotArea.Elements<C.ValueAxis>()) {
                var logBase = new C.LogBase { Val = 10D };
                axis.GetFirstChild<C.Scaling>()!.AddChild(logBase, true);
                PowerPointPackageFixture.WriteChartSpace(chart, markup);
                Assert.False(chart.TryGetOfficeSnapshot(out _));

                logBase.Remove();
                PowerPointPackageFixture.WriteChartSpace(chart, markup);
                Assert.True(chart.TryGetOfficeSnapshot(out _));

                var minimum = new C.MinAxisValue { Val = 0D };
                axis.GetFirstChild<C.Scaling>()!.AddChild(minimum, true);
                PowerPointPackageFixture.WriteChartSpace(chart, markup);
                Assert.False(chart.TryGetOfficeSnapshot(out _));

                minimum.Remove();
                PowerPointPackageFixture.WriteChartSpace(chart, markup);
                Assert.True(chart.TryGetOfficeSnapshot(out _));

                var maximum = new C.MaxAxisValue { Val = 10D };
                axis.GetFirstChild<C.Scaling>()!.AddChild(maximum, true);
                PowerPointPackageFixture.WriteChartSpace(chart, markup);
                Assert.False(chart.TryGetOfficeSnapshot(out _));

                maximum.Remove();
                PowerPointPackageFixture.WriteChartSpace(chart, markup);
                Assert.True(chart.TryGetOfficeSnapshot(out _));

                C.Orientation orientation =
                    axis.GetFirstChild<C.Scaling>()!
                        .GetFirstChild<C.Orientation>()!;
                orientation.Val = C.OrientationValues.MaxMin;
                PowerPointPackageFixture.WriteChartSpace(chart, markup);
                Assert.False(chart.TryGetOfficeSnapshot(out _));

                orientation.Val = C.OrientationValues.MinMax;
                PowerPointPackageFixture.WriteChartSpace(chart, markup);
                Assert.True(chart.TryGetOfficeSnapshot(out _));

                C.Delete delete = axis.GetFirstChild<C.Delete>()!;
                delete.Val = true;
                PowerPointPackageFixture.WriteChartSpace(chart, markup);
                Assert.False(chart.TryGetOfficeSnapshot(out _));

                delete.Val = false;
                PowerPointPackageFixture.WriteChartSpace(chart, markup);
                Assert.True(chart.TryGetOfficeSnapshot(out _));

                var majorUnit = new C.MajorUnit { Val = 2D };
                axis.AddChild(majorUnit, true);
                PowerPointPackageFixture.WriteChartSpace(chart, markup);
                Assert.False(chart.TryGetOfficeSnapshot(out _));

                majorUnit.Remove();
                PowerPointPackageFixture.WriteChartSpace(chart, markup);
                Assert.True(chart.TryGetOfficeSnapshot(out _));

                var minorUnit = new C.MinorUnit { Val = 1D };
                axis.AddChild(minorUnit, true);
                PowerPointPackageFixture.WriteChartSpace(chart, markup);
                Assert.False(chart.TryGetOfficeSnapshot(out _));

                minorUnit.Remove();
                PowerPointPackageFixture.WriteChartSpace(chart, markup);
                Assert.True(chart.TryGetOfficeSnapshot(out _));

                C.Crosses crosses = axis.GetFirstChild<C.Crosses>()!;
                crosses.Val = C.CrossesValues.Maximum;
                PowerPointPackageFixture.WriteChartSpace(chart, markup);
                Assert.False(chart.TryGetOfficeSnapshot(out _));

                crosses.Val = C.CrossesValues.AutoZero;
                PowerPointPackageFixture.WriteChartSpace(chart, markup);
                Assert.True(chart.TryGetOfficeSnapshot(out _));

                var crossesAt = new C.CrossesAt { Val = 1D };
                axis.AddChild(crossesAt, true);
                PowerPointPackageFixture.WriteChartSpace(chart, markup);
                Assert.False(chart.TryGetOfficeSnapshot(out _));

                crossesAt.Remove();
                PowerPointPackageFixture.WriteChartSpace(chart, markup);
                Assert.True(chart.TryGetOfficeSnapshot(out _));

                C.TickLabelPosition tickLabels =
                    axis.GetFirstChild<C.TickLabelPosition>()!;
                tickLabels.Val = C.TickLabelPositionValues.None;
                PowerPointPackageFixture.WriteChartSpace(chart, markup);
                Assert.False(chart.TryGetOfficeSnapshot(out _));

                tickLabels.Val = C.TickLabelPositionValues.High;
                PowerPointPackageFixture.WriteChartSpace(chart, markup);
                Assert.False(chart.TryGetOfficeSnapshot(out _));

                tickLabels.Val = null;
                PowerPointPackageFixture.WriteChartSpace(chart, markup);
                Assert.False(chart.TryGetOfficeSnapshot(out _));

                tickLabels.Val = C.TickLabelPositionValues.NextTo;
                PowerPointPackageFixture.WriteChartSpace(chart, markup);
                Assert.True(chart.TryGetOfficeSnapshot(out _));

                axis.AddChild(new C.DisplayUnits(
                    new C.BuiltInUnit {
                        Val = C.BuiltInUnitValues.Millions
                    }), true);
                PowerPointPackageFixture.WriteChartSpace(chart, markup);
                Assert.False(chart.TryGetOfficeSnapshot(out _));

                axis.GetFirstChild<C.DisplayUnits>()!.Remove();
                PowerPointPackageFixture.WriteChartSpace(chart, markup);
                Assert.True(chart.TryGetOfficeSnapshot(out _));

                C.NumberingFormat numberingFormat =
                    axis.GetFirstChild<C.NumberingFormat>()!;
                string? originalFormat = numberingFormat.FormatCode?.Value;
                // Spreadsheet formats draw through the cell formatter; an invalid code draws as General.
                numberingFormat.FormatCode = "0.0\"x";
                PowerPointPackageFixture.WriteChartSpace(chart, markup);
                Assert.True(chart.TryGetOfficeSnapshot(out OfficeChartSnapshot invalidFormat));
                Assert.DoesNotContain("0.0\"x", new[] { invalidFormat.Layout.HorizontalAxisNumberFormat, invalidFormat.Layout.VerticalAxisNumberFormat });

                numberingFormat.FormatCode = "0.00E+00";
                PowerPointPackageFixture.WriteChartSpace(chart, markup);
                Assert.True(chart.TryGetOfficeSnapshot(out _));

                numberingFormat.FormatCode = "\"E+00\"0.0x";
                PowerPointPackageFixture.WriteChartSpace(chart, markup);
                Assert.True(chart.TryGetOfficeSnapshot(out _));

                numberingFormat.FormatCode = originalFormat;
                PowerPointPackageFixture.WriteChartSpace(chart, markup);
                Assert.True(chart.TryGetOfficeSnapshot(out _));
            }
        }

        [Fact]
        public void BubbleChart_SetBubbleSizingUpdatesEveryNativeBubbleGroup() {
            using PowerPointDocument presentation =
                PowerPointDocument.Create(new MemoryStream());
            PowerPointChart chart = presentation.AddSlide().AddChart(
                OfficeChartType.Bubble,
                CreateBubbleData(
                    new[] { 1D },
                    new[] { 2D },
                    new[] { 4D }));
            C.ChartSpace markup = PowerPointPackageFixture.ReadChartSpace(chart);
            C.PlotArea plotArea = markup.GetFirstChild<C.Chart>()!
                .GetFirstChild<C.PlotArea>()!;
            C.BubbleChart original = plotArea.GetFirstChild<C.BubbleChart>()!;
            C.BubbleChart secondary =
                (C.BubbleChart)original.CloneNode(true);
            secondary.GetFirstChild<C.BubbleScale>()!.Val = 75U;
            secondary.GetFirstChild<C.SizeRepresents>()!.Val =
                C.SizeRepresentsValues.Area;
            plotArea.InsertAfter(secondary, original);

            PowerPointPackageFixture.WriteChartSpace(chart, markup);
            chart.BubbleSizing(180U, OfficeChartBubbleSizeMode.Width);

            plotArea = PowerPointPackageFixture.ReadChartSpace(chart).GetFirstChild<C.Chart>()!.PlotArea!;
            Assert.Equal(2, plotArea.Elements<C.BubbleChart>().Count());
            Assert.All(plotArea.Elements<C.BubbleChart>(), bubble => {
                Assert.Equal(180U,
                    bubble.GetFirstChild<C.BubbleScale>()!.Val!.Value);
                Assert.Equal(C.SizeRepresentsValues.Width,
                    bubble.GetFirstChild<C.SizeRepresents>()!.Val!.Value);
            });
        }

        [Fact]
        public void BubbleChart_RejectsUnsupportedFillStyles() {
            using PowerPointDocument presentation =
                PowerPointDocument.Create(new MemoryStream());
            PowerPointChart chart = presentation.AddSlide().AddChart(
                OfficeChartType.Bubble,
                CreateBubbleData(
                    new[] { 1D },
                    new[] { 2D },
                    new[] { 4D },
                    seriesColor: OfficeColor.Parse("#112233")));
            C.ChartSpace markup = PowerPointPackageFixture.ReadChartSpace(chart);
            C.BubbleChartSeries nativeSeries = markup
                .Descendants<C.BubbleChartSeries>().Single();
            C.ChartShapeProperties seriesProperties =
                nativeSeries.GetFirstChild<C.ChartShapeProperties>() ??
                nativeSeries.AppendChild(new C.ChartShapeProperties());
            seriesProperties.RemoveAllChildren<DocumentFormat.OpenXml.Drawing.SolidFill>();
            seriesProperties.PrependChild(new DocumentFormat.OpenXml.Drawing.NoFill());
            PowerPointPackageFixture.WriteChartSpace(chart, markup);
            Assert.True(chart.TryGetOfficeSnapshot(out var noSeriesFill));
            Assert.True(noSeriesFill.Data.Series[0].SeriesStyle!.NoFill);

            seriesProperties.RemoveAllChildren<DocumentFormat.OpenXml.Drawing.NoFill>();
            seriesProperties.PrependChild(
                new DocumentFormat.OpenXml.Drawing.GradientFill());
            PowerPointPackageFixture.WriteChartSpace(chart, markup);
            Assert.False(chart.TryGetOfficeSnapshot(out _));

            seriesProperties.RemoveAllChildren<DocumentFormat.OpenXml.Drawing.GradientFill>();
            seriesProperties.PrependChild(new DocumentFormat.OpenXml.Drawing.SolidFill(
                new DocumentFormat.OpenXml.Drawing.RgbColorModelHex {
                    Val = "112233"
                }));
            C.DataPoint point = nativeSeries.PrependChild(new C.DataPoint(
                new C.Index { Val = 0U },
                new C.ChartShapeProperties(
                    new DocumentFormat.OpenXml.Drawing.NoFill())));
            PowerPointPackageFixture.WriteChartSpace(chart, markup);
            Assert.True(chart.TryGetOfficeSnapshot(out OfficeChartSnapshot noFillSnapshot));
            Assert.True(noFillSnapshot.Data.Series[0].PointStyles![0]!.NoFill);

            C.ChartShapeProperties pointProperties =
                point.GetFirstChild<C.ChartShapeProperties>()!;
            pointProperties.RemoveAllChildren<DocumentFormat.OpenXml.Drawing.NoFill>();
            pointProperties.Append(new DocumentFormat.OpenXml.Drawing.PatternFill());
            PowerPointPackageFixture.WriteChartSpace(chart, markup);
            Assert.False(chart.TryGetOfficeSnapshot(out _));

            pointProperties.RemoveAllChildren<DocumentFormat.OpenXml.Drawing.PatternFill>();
            pointProperties.Append(new DocumentFormat.OpenXml.Drawing.Outline(
                new DocumentFormat.OpenXml.Drawing.SolidFill(
                    new DocumentFormat.OpenXml.Drawing.RgbColorModelHex {
                        Val = "445566"
                    })));
            PowerPointPackageFixture.WriteChartSpace(chart, markup);
            Assert.True(chart.TryGetOfficeSnapshot(out OfficeChartSnapshot outlineSnapshot));
            Assert.Equal(OfficeColor.Parse("#445566"), outlineSnapshot.Data.Series[0].PointStyles![0]!.OutlineColor);
        }

        [Fact]
        public void BubbleChart_SetSeriesFillColorReplacesImageAndGroupFills() {
            using PowerPointDocument presentation =
                PowerPointDocument.Create(new MemoryStream());
            PowerPointChart chart = presentation.AddSlide().AddChart(
                OfficeChartType.Bubble,
                CreateBubbleData(
                    new[] { 1D },
                    new[] { 2D },
                    new[] { 4D },
                    seriesColor: OfficeColor.Parse("#112233")));
            C.ChartSpace markup = PowerPointPackageFixture.ReadChartSpace(chart);
            C.ChartShapeProperties properties = markup
                .Descendants<C.BubbleChartSeries>().Single()
                .GetFirstChild<C.ChartShapeProperties>()!;
            properties.RemoveAllChildren<A.SolidFill>();
            properties.PrependChild(new A.BlipFill());

            PowerPointPackageFixture.WriteChartSpace(chart, markup);
            chart.SetSeriesFillColor(0, OfficeColor.Parse("445566"));

            markup = PowerPointPackageFixture.ReadChartSpace(chart);
            properties = markup.Descendants<C.BubbleChartSeries>().Single().GetFirstChild<C.ChartShapeProperties>()!;
            Assert.Null(properties.GetFirstChild<A.BlipFill>());
            Assert.Equal("445566", properties.GetFirstChild<A.SolidFill>()!
                .RgbColorModelHex!.Val!.Value);

            properties.RemoveAllChildren<A.SolidFill>();
            properties.PrependChild(new A.GroupFill());
            PowerPointPackageFixture.WriteChartSpace(chart, markup);
            chart.SetSeriesFillColor(0, OfficeColor.Parse("778899"));

            properties = PowerPointPackageFixture.ReadChartSpace(chart).Descendants<C.BubbleChartSeries>().Single().GetFirstChild<C.ChartShapeProperties>()!;
            Assert.Null(properties.GetFirstChild<A.GroupFill>());
            Assert.Equal("778899", properties.GetFirstChild<A.SolidFill>()!
                .RgbColorModelHex!.Val!.Value);
            Assert.Empty(PowerPointPackageFixture.ValidateChart(chart));
        }

        [Fact]
        public void BubbleChart_RejectsUnsupportedSeriesOutlineFills() {
            using PowerPointDocument presentation =
                PowerPointDocument.Create(new MemoryStream());
            PowerPointChart chart = presentation.AddSlide().AddChart(
                OfficeChartType.Bubble,
                CreateBubbleData(
                    new[] { 1D },
                    new[] { 2D },
                    new[] { 4D },
                    seriesColor: OfficeColor.Parse("#112233")));
            C.ChartSpace markup = PowerPointPackageFixture.ReadChartSpace(chart);
            C.BubbleChartSeries nativeSeries = markup
                .Descendants<C.BubbleChartSeries>().Single();
            C.ChartShapeProperties properties =
                nativeSeries.GetFirstChild<C.ChartShapeProperties>() ??
                nativeSeries.AppendChild(new C.ChartShapeProperties());
            DocumentFormat.OpenXml.Drawing.Outline outline =
                properties.GetFirstChild<DocumentFormat.OpenXml.Drawing.Outline>() ??
                properties.AppendChild(new DocumentFormat.OpenXml.Drawing.Outline());
            outline.RemoveAllChildren<DocumentFormat.OpenXml.Drawing.SolidFill>();
            outline.Append(new DocumentFormat.OpenXml.Drawing.GradientFill());

            PowerPointPackageFixture.WriteChartSpace(chart, markup);
            Assert.False(chart.TryGetOfficeSnapshot(out _));

            outline.RemoveAllChildren<DocumentFormat.OpenXml.Drawing.GradientFill>();
            outline.Append(new DocumentFormat.OpenXml.Drawing.PresetDash {
                Val = DocumentFormat.OpenXml.Drawing.PresetLineDashValues.Dash
            });
            PowerPointPackageFixture.WriteChartSpace(chart, markup);
            Assert.False(chart.TryGetOfficeSnapshot(out _));

            outline.RemoveAllChildren<DocumentFormat.OpenXml.Drawing.PresetDash>();
            outline.Append(new DocumentFormat.OpenXml.Drawing.CustomDash());
            PowerPointPackageFixture.WriteChartSpace(chart, markup);
            Assert.False(chart.TryGetOfficeSnapshot(out _));

            outline.RemoveAllChildren<DocumentFormat.OpenXml.Drawing.CustomDash>();
            outline.CompoundLineType =
                DocumentFormat.OpenXml.Drawing.CompoundLineValues.Double;
            PowerPointPackageFixture.WriteChartSpace(chart, markup);
            Assert.False(chart.TryGetOfficeSnapshot(out _));

            outline.CompoundLineType =
                DocumentFormat.OpenXml.Drawing.CompoundLineValues.Single;
            PowerPointPackageFixture.WriteChartSpace(chart, markup);
            Assert.False(chart.TryGetOfficeSnapshot(out _));

            outline.PrependChild(new DocumentFormat.OpenXml.Drawing.SolidFill(
                new DocumentFormat.OpenXml.Drawing.RgbColorModelHex {
                    Val = "445566"
                }));
            PowerPointPackageFixture.WriteChartSpace(chart, markup);
            Assert.True(chart.TryGetOfficeSnapshot(out _));
        }

        [Fact]
        public void BubbleChart_LineColorReplacesUnsupportedOutlineFills() {
            using PowerPointDocument presentation =
                PowerPointDocument.Create(new MemoryStream());
            PowerPointChart chart = presentation.AddSlide().AddChart(
                OfficeChartType.Bubble,
                CreateBubbleData(
                    new[] { 1D },
                    new[] { 2D },
                    new[] { 4D }));
            C.ChartSpace markup = PowerPointPackageFixture.ReadChartSpace(chart);
            C.BubbleChartSeries nativeSeries = markup.Descendants<C.BubbleChartSeries>().Single();
            C.ChartShapeProperties properties =
                nativeSeries.GetFirstChild<C.ChartShapeProperties>() ??
                nativeSeries.InsertAfter(
                    new C.ChartShapeProperties(),
                    nativeSeries.GetFirstChild<C.SeriesText>())!;
            A.Outline outline = properties.GetFirstChild<A.Outline>() ??
                properties.AppendChild(new A.Outline());
            outline.RemoveAllChildren<A.SolidFill>();
            outline.Append(new A.GradientFill());

            PowerPointPackageFixture.WriteChartSpace(chart, markup);
            chart.SetSeriesLineColor(0, OfficeColor.Parse("445566"), width: OfficeLength.Points(1.25D));

            markup = PowerPointPackageFixture.ReadChartSpace(chart);
            outline = markup.Descendants<C.BubbleChartSeries>().Single().GetFirstChild<C.ChartShapeProperties>()!.GetFirstChild<A.Outline>()!;
            Assert.Null(outline.GetFirstChild<A.GradientFill>());
            Assert.Equal("445566",
                outline.GetFirstChild<A.SolidFill>()!
                    .GetFirstChild<A.RgbColorModelHex>()!.Val!.Value);

            outline.RemoveAllChildren<A.SolidFill>();
            outline.Append(new A.PatternFill());
            PowerPointPackageFixture.WriteChartSpace(chart, markup);
            chart.SetSeriesLineColor(0, OfficeColor.Parse("778899"), width: OfficeLength.Points(1.5D));

            markup = PowerPointPackageFixture.ReadChartSpace(chart);
            outline = markup.Descendants<C.BubbleChartSeries>().Single().GetFirstChild<C.ChartShapeProperties>()!.GetFirstChild<A.Outline>()!;
            Assert.Null(outline.GetFirstChild<A.PatternFill>());
            Assert.Equal("778899",
                outline.GetFirstChild<A.SolidFill>()!
                    .GetFirstChild<A.RgbColorModelHex>()!.Val!.Value);

            outline.Append(new A.PresetDash {
                Val = A.PresetLineDashValues.Dash
            });
            PowerPointPackageFixture.WriteChartSpace(chart, markup);
            chart.SetSeriesLineColor(
                0, OfficeColor.Parse("AABBCC"), width: OfficeLength.Points(2D));

            markup = PowerPointPackageFixture.ReadChartSpace(chart);
            outline = markup.Descendants<C.BubbleChartSeries>().Single().GetFirstChild<C.ChartShapeProperties>()!.GetFirstChild<A.Outline>()!;
            List<OpenXmlElement> outlineChildren =
                outline.ChildElements.ToList();
            Assert.True(
                outlineChildren.FindIndex(child => child is A.SolidFill) <
                outlineChildren.FindIndex(child => child is A.PresetDash));
            Assert.Empty(PowerPointPackageFixture.ValidateChart(chart));
        }

        [Fact]
        public void BubbleChart_UpdateDataMaterializesColorOnlyForNewSeries() {
            using PowerPointDocument presentation =
                PowerPointDocument.Create(new MemoryStream());
            var initial = new OfficeChartData(
                new[] { "1" },
                new[] {
                    OfficeSeries.CreateBubble(
                        "Existing", new[] { 1D }, new[] { 2D },
                        new[] { 4D }, OfficeColor.Parse("#112233"))
                });
            PowerPointChart chart = presentation.AddSlide().AddChart(
                OfficeChartType.Bubble, initial);
            var updated = new OfficeChartData(
                new[] { "1" },
                new[] {
                    OfficeSeries.CreateBubble(
                        "Existing", new[] { 3D }, new[] { 5D },
                        new[] { 9D }),
                    OfficeSeries.CreateBubble(
                        "Added", new[] { 7D }, new[] { 11D },
                        new[] { 16D })
                });

            chart.UpdateData(updated);

            Assert.True(chart.TryGetOfficeSnapshot(
                out OfficeChartSnapshot snapshot));
            Assert.Equal(
                OfficeColor.Parse("#112233"),
                snapshot.Data.Series[0].Color);
            Assert.Equal(
                OfficeChartStyle.Default.GetSeriesColor(1),
                snapshot.Data.Series[1].Color);
            Assert.Empty(PowerPointPackageFixture.ValidateChart(chart));
        }

        [Fact]
        public void BubbleChart_RejectsNativeVaryColors() {
            using PowerPointDocument presentation =
                PowerPointDocument.Create(new MemoryStream());
            PowerPointChart chart = presentation.AddSlide().AddChart(
                OfficeChartType.Bubble,
                CreateBubbleData(
                    new[] { 1D },
                    new[] { 2D },
                    new[] { 4D }));
            C.ChartSpace markup = PowerPointPackageFixture.ReadChartSpace(chart);
            C.VaryColors varyColors = markup.Descendants<C.BubbleChart>().Single()
                .GetFirstChild<C.VaryColors>()!;

            varyColors.Val = true;
            PowerPointPackageFixture.WriteChartSpace(chart, markup);
            Assert.False(chart.TryGetOfficeSnapshot(out _));

            varyColors.Val = null;
            PowerPointPackageFixture.WriteChartSpace(chart, markup);
            Assert.False(chart.TryGetOfficeSnapshot(out _));

            varyColors.Val = false;
            PowerPointPackageFixture.WriteChartSpace(chart, markup);
            Assert.True(chart.TryGetOfficeSnapshot(out _));
        }

        [Fact]
        public void BubbleChart_RejectsTrendlinesButKeepsErrorBarsInSharedSnapshots() {
            using PowerPointDocument presentation =
                PowerPointDocument.Create(new MemoryStream());
            PowerPointChart chart = presentation.AddSlide().AddChart(
                OfficeChartType.Bubble,
                CreateBubbleData(
                    new[] { 1D, 2D },
                    new[] { 2D, 4D },
                    new[] { 4D, 9D }));

            chart.SetSeriesTrendline(0, new OfficeChartTrendline(OfficeChartTrendlineType.Linear));

            Assert.NotNull(PowerPointPackageFixture.ReadChartSpace(chart).Descendants<C.Trendline>().Single());
            Assert.False(chart.TryGetOfficeSnapshot(out _));

            C.ChartSpace markup = PowerPointPackageFixture.ReadChartSpace(chart);
            C.BubbleChartSeries series = markup
                .Descendants<C.BubbleChartSeries>().Single();
            series.RemoveAllChildren<C.Trendline>();
            series.Append(new C.ErrorBars());
            PowerPointPackageFixture.WriteChartSpace(chart, markup);
            Assert.True(chart.TryGetOfficeSnapshot(out _));
        }

        [Fact]
        public void BubbleChart_UpdateDataPreservesExportOnlyNativeStyles() {
            using PowerPointDocument presentation =
                PowerPointDocument.Create(new MemoryStream());
            PowerPointChart chart = presentation.AddSlide().AddChart(
                OfficeChartType.Bubble,
                CreateBubbleData(
                    new[] { 1D, 2D },
                    new[] { 2D, 4D },
                    new[] { 4D, 9D }));
            chart.SetSeriesTrendline(0, new OfficeChartTrendline(OfficeChartTrendlineType.Linear));

            chart.UpdateData(CreateBubbleData(
                new[] { 3D, 6D },
                new[] { 5D, 10D },
                new[] { 16D, 25D }));

            Assert.Single(PowerPointPackageFixture.ReadChartSpace(chart).Descendants<C.Trendline>());
            chart.SetSeriesTrendline(0, null);
            Assert.True(chart.TryGetOfficeSnapshot(
                out OfficeChartSnapshot snapshot));
            OfficeSeries series = Assert.Single(snapshot.Data.Series);
            Assert.Equal(new[] { 3D, 6D }, series.XValues);
            Assert.Equal(new[] { 5D, 10D }, series.Values);
            Assert.Equal(new[] { 16D, 25D }, series.BubbleSizes);
        }

        [Fact]
        public void BubbleChart_UpdateDataPreservesNoncontiguousSeriesStyles() {
            using PowerPointDocument presentation =
                PowerPointDocument.Create(new MemoryStream());
            var initial = new OfficeChartData(new[] { "1" }, new[] {
                OfficeSeries.CreateBubble(
                    "First", new[] { 1D }, new[] { 2D }, new[] { 4D }),
                OfficeSeries.CreateBubble(
                    "Second", new[] { 3D }, new[] { 4D }, new[] { 9D })
            });
            PowerPointChart chart = presentation.AddSlide().AddChart(
                OfficeChartType.Bubble, initial);
            chart.SetSeriesTrendline(0, new OfficeChartTrendline(OfficeChartTrendlineType.Linear));
            C.ChartSpace markup = PowerPointPackageFixture.ReadChartSpace(chart);
            C.BubbleChartSeries[] nativeSeries = markup
                .Descendants<C.BubbleChartSeries>().ToArray();
            nativeSeries[0].Index!.Val = 5U;
            nativeSeries[0].Order!.Val = 5U;
            nativeSeries[1].Index!.Val = 9U;
            nativeSeries[1].Order!.Val = 9U;
            var updated = new OfficeChartData(new[] { "5" }, new[] {
                OfficeSeries.CreateBubble(
                    "First", new[] { 5D }, new[] { 6D }, new[] { 16D }),
                OfficeSeries.CreateBubble(
                    "Second", new[] { 7D }, new[] { 8D }, new[] { 25D })
            });

            PowerPointPackageFixture.WriteChartSpace(chart, markup);
            chart.UpdateData(updated);

            nativeSeries = PowerPointPackageFixture.ReadChartSpace(chart).Descendants<C.BubbleChartSeries>().ToArray();
            Assert.NotNull(nativeSeries[0].GetFirstChild<C.Trendline>());
            Assert.Null(nativeSeries[1].GetFirstChild<C.Trendline>());
            Assert.Equal(0U, nativeSeries[0].Index!.Val!.Value);
            Assert.Equal(1U, nativeSeries[1].Index!.Val!.Value);
            Assert.Equal("6", nativeSeries[0].GetFirstChild<C.YValues>()!
                .NumberReference!
                .NumberingCache!.Elements<C.NumericPoint>().Single()
                .NumericValue!.Text);
        }

        [Fact]
        public void BubbleChart_UpdateDataPreservesAxesByReferencedIdentity() {
            using PowerPointDocument presentation =
                PowerPointDocument.Create(new MemoryStream());
            PowerPointChart chart = presentation.AddSlide().AddChart(
                OfficeChartType.Bubble,
                CreateBubbleData(
                    new[] { 1D },
                    new[] { 2D },
                    new[] { 4D }));
            C.ChartSpace markup = PowerPointPackageFixture.ReadChartSpace(chart);
            C.PlotArea plotArea = markup.GetFirstChild<C.Chart>()!
                .GetFirstChild<C.PlotArea>()!;
            C.BubbleChart nativeChart =
                plotArea.GetFirstChild<C.BubbleChart>()!;
            uint[] referencedIds = nativeChart.Elements<C.AxisId>()
                .Select(axis => axis.Val!.Value).ToArray();
            C.ValueAxis xAxis = plotArea.Elements<C.ValueAxis>().Single(axis =>
                axis.AxisId!.Val!.Value == referencedIds[0]);
            C.ValueAxis yAxis = plotArea.Elements<C.ValueAxis>().Single(axis =>
                axis.AxisId!.Val!.Value == referencedIds[1]);
            xAxis.NumberingFormat!.FormatCode = "0.00x";
            yAxis.NumberingFormat!.FormatCode = "0.00y";
            yAxis.Remove();
            plotArea.InsertBefore(yAxis, xAxis);

            PowerPointPackageFixture.WriteChartSpace(chart, markup);
            chart.UpdateData(CreateBubbleData(
                new[] { 3D },
                new[] { 5D },
                new[] { 16D }));

            plotArea = PowerPointPackageFixture.ReadChartSpace(chart).GetFirstChild<C.Chart>()!
                .GetFirstChild<C.PlotArea>()!;
            nativeChart = plotArea.GetFirstChild<C.BubbleChart>()!;
            referencedIds = nativeChart.Elements<C.AxisId>()
                .Select(axis => axis.Val!.Value).ToArray();
            xAxis = plotArea.Elements<C.ValueAxis>().Single(axis =>
                axis.AxisId!.Val!.Value == referencedIds[0]);
            yAxis = plotArea.Elements<C.ValueAxis>().Single(axis =>
                axis.AxisId!.Val!.Value == referencedIds[1]);
            Assert.Equal("0.00x", xAxis.NumberingFormat!.FormatCode!.Value);
            Assert.Equal(C.AxisPositionValues.Bottom,
                xAxis.AxisPosition!.Val!.Value);
            Assert.Equal("0.00y", yAxis.NumberingFormat!.FormatCode!.Value);
            Assert.Equal(C.AxisPositionValues.Left,
                yAxis.AxisPosition!.Val!.Value);
        }

        [Fact]
        public void BubbleChart_UpdateDataReplacesNonSolidSeriesFill() {
            using PowerPointDocument presentation =
                PowerPointDocument.Create(new MemoryStream());
            PowerPointChart chart = presentation.AddSlide().AddChart(
                OfficeChartType.Bubble,
                CreateBubbleData(
                    new[] { 1D },
                    new[] { 2D },
                    new[] { 4D },
                    seriesColor: OfficeColor.Parse("#112233")));
            C.ChartSpace markup = PowerPointPackageFixture.ReadChartSpace(chart);
            C.ChartShapeProperties properties = markup
                .Descendants<C.BubbleChartSeries>().Single()
                .GetFirstChild<C.ChartShapeProperties>()!;
            properties.RemoveAllChildren<A.SolidFill>();
            properties.PrependChild(new A.GradientFill());

            PowerPointPackageFixture.WriteChartSpace(chart, markup);
            chart.UpdateData(CreateBubbleData(
                new[] { 3D },
                new[] { 5D },
                new[] { 16D },
                seriesColor: OfficeColor.Parse("#445566")));

            properties = PowerPointPackageFixture.ReadChartSpace(chart).Descendants<C.BubbleChartSeries>().Single()
                .GetFirstChild<C.ChartShapeProperties>()!;
            Assert.Null(properties.GetFirstChild<A.GradientFill>());
            Assert.Equal("445566", properties.GetFirstChild<A.SolidFill>()!
                .RgbColorModelHex!.Val!.Value);
            Assert.Empty(PowerPointPackageFixture.ValidateChart(chart));
        }

        [Fact]
        public void BubbleChart_UpdateDataReplacesNonSolidSeriesOutlineFill() {
            using PowerPointDocument presentation =
                PowerPointDocument.Create(new MemoryStream());
            PowerPointChart chart = presentation.AddSlide().AddChart(
                OfficeChartType.Bubble,
                CreateBubbleData(
                    new[] { 1D },
                    new[] { 2D },
                    new[] { 4D },
                    seriesColor: OfficeColor.Parse("#112233")));
            C.ChartSpace markup = PowerPointPackageFixture.ReadChartSpace(chart);
            A.Outline outline = markup.Descendants<C.BubbleChartSeries>().Single()
                .GetFirstChild<C.ChartShapeProperties>()!
                .GetFirstChild<A.Outline>()!;
            outline.RemoveAllChildren<A.SolidFill>();
            outline.Append(new A.GradientFill());

            PowerPointPackageFixture.WriteChartSpace(chart, markup);
            chart.UpdateData(CreateBubbleData(
                new[] { 3D },
                new[] { 5D },
                new[] { 16D },
                seriesColor: OfficeColor.Parse("#445566"),
                markerOutlineColor: OfficeColor.Parse("#778899"),
                markerOutlineWidth: 1.5D));

            markup = PowerPointPackageFixture.ReadChartSpace(chart);
            outline = markup.Descendants<C.BubbleChartSeries>().Single()
                .GetFirstChild<C.ChartShapeProperties>()!
                .GetFirstChild<A.Outline>()!;
            Assert.Null(outline.GetFirstChild<A.GradientFill>());
            Assert.Equal("778899", outline.GetFirstChild<A.SolidFill>()!
                .RgbColorModelHex!.Val!.Value);

            outline.RemoveAllChildren<A.SolidFill>();
            outline.Append(new A.GroupFill());
            PowerPointPackageFixture.WriteChartSpace(chart, markup);
            chart.UpdateData(CreateBubbleData(
                new[] { 7D },
                new[] { 11D },
                new[] { 25D },
                seriesColor: OfficeColor.Parse("#445566"),
                showMarkerOutline: false));

            outline = PowerPointPackageFixture.ReadChartSpace(chart).Descendants<C.BubbleChartSeries>().Single()
                .GetFirstChild<C.ChartShapeProperties>()!
                .GetFirstChild<A.Outline>()!;
            Assert.Null(outline.GetFirstChild<A.GroupFill>());
            Assert.NotNull(outline.GetFirstChild<A.NoFill>());
            Assert.Empty(PowerPointPackageFixture.ValidateChart(chart));
        }

        [Fact]
        public void BubbleChart_UpdateDataPreservesOutlineColorForWidthOnlyChange() {
            using PowerPointDocument presentation =
                PowerPointDocument.Create(new MemoryStream());
            PowerPointChart chart = presentation.AddSlide().AddChart(
                OfficeChartType.Bubble,
                CreateBubbleData(
                    new[] { 1D },
                    new[] { 2D },
                    new[] { 4D },
                    seriesColor: OfficeColor.Parse("#112233")));

            chart.UpdateData(CreateBubbleData(
                new[] { 3D },
                new[] { 5D },
                new[] { 16D },
                markerOutlineWidth: 2.5D));

            A.Outline outline = PowerPointPackageFixture.ReadChartSpace(chart).Descendants<C.BubbleChartSeries>().Single()
                .GetFirstChild<C.ChartShapeProperties>()!
                .GetFirstChild<A.Outline>()!;
            Assert.Equal("112233", outline.GetFirstChild<A.SolidFill>()!
                .RgbColorModelHex!.Val!.Value);
            Assert.Equal(global::OfficeIMO.OfficeLength.Points(2.5D).ToEmus(),
                outline.Width!.Value);
            Assert.Empty(PowerPointPackageFixture.ValidateChart(chart));
        }

        [Fact]
        public void BubbleChart_UpdateDataPreservesNonFillPointFormatting() {
            using PowerPointDocument presentation =
                PowerPointDocument.Create(new MemoryStream());
            PowerPointChart chart = presentation.AddSlide().AddChart(
                OfficeChartType.Bubble,
                CreateBubbleData(
                    new[] { 1D },
                    new[] { 2D },
                    new[] { 4D }));
            C.ChartSpace markup = PowerPointPackageFixture.ReadChartSpace(chart);
            C.BubbleChartSeries nativeSeries = markup
                .Descendants<C.BubbleChartSeries>().Single();
            var nativePoint = new C.DataPoint(
                new C.Index { Val = 0U },
                new C.ChartShapeProperties(
                    new A.SolidFill(
                        new A.RgbColorModelHex { Val = "112233" }),
                    new A.Outline(
                        new A.SolidFill(
                            new A.RgbColorModelHex { Val = "AABBCC" })) {
                        Width = (int)global::OfficeIMO.OfficeLength.Points(1.25D).ToEmus()
                    }));
            nativeSeries.AddChild(nativePoint, true);

            PowerPointPackageFixture.WriteChartSpace(chart, markup);
            chart.UpdateData(CreateBubbleData(
                new[] { 3D },
                new[] { 5D },
                new[] { 16D },
                pointColors: new OfficeColor?[] {
                    OfficeColor.Parse("#445566")
                }));

            C.DataPoint point = PowerPointPackageFixture.ReadChartSpace(chart).Descendants<C.BubbleChartSeries>().Single()
                .Elements<C.DataPoint>().Single();
            C.ChartShapeProperties properties =
                point.GetFirstChild<C.ChartShapeProperties>()!;
            Assert.Equal("445566", properties.GetFirstChild<A.SolidFill>()!
                .RgbColorModelHex!.Val!.Value);
            A.Outline outline = properties.GetFirstChild<A.Outline>()!;
            Assert.Equal("AABBCC", outline.GetFirstChild<A.SolidFill>()!
                .RgbColorModelHex!.Val!.Value);
            Assert.Equal(global::OfficeIMO.OfficeLength.Points(1.25D).ToEmus(),
                outline.Width!.Value);
            List<ValidationErrorInfo> validation = PowerPointPackageFixture.ValidateChart(chart)
                .ToList();
            Assert.True(validation.Count == 0, string.Join(
                Environment.NewLine, validation.Select(error =>
                    (error.Path?.XPath ?? string.Empty) + ": " +
                    error.Description)));
        }

        [Fact]
        public void BubbleChart_ResolvesThemeColorsInParameterlessSnapshots() {
            using PowerPointDocument presentation =
                PowerPointDocument.Create(new MemoryStream());
            presentation.ThemeColor(OfficeColorRole.Accent3, OfficeColor.Parse("2468AC"));
            presentation.ThemeColor(OfficeColorRole.Accent4, OfficeColor.Parse("97531B"));
            PowerPointChart chart = presentation.AddSlide().AddChart(
                OfficeChartType.Bubble,
                CreateBubbleData(
                    new[] { 1D },
                    new[] { 2D },
                    new[] { 4D },
                    seriesColor: OfficeColor.Parse("#112233")));
            C.ChartSpace markup = PowerPointPackageFixture.ReadChartSpace(chart);
            C.BubbleChartSeries series = markup
                .Descendants<C.BubbleChartSeries>().Single();
            C.ChartShapeProperties seriesProperties =
                series.GetFirstChild<C.ChartShapeProperties>()!;
            seriesProperties.RemoveAllChildren<A.SolidFill>();
            seriesProperties.PrependChild(new A.SolidFill(
                new A.SchemeColor { Val = A.SchemeColorValues.Accent3 }));
            A.Outline outline = seriesProperties.GetFirstChild<A.Outline>() ??
                seriesProperties.AppendChild(new A.Outline());
            outline.RemoveAllChildren<A.SolidFill>();
            outline.PrependChild(new A.SolidFill(
                new A.SchemeColor { Val = A.SchemeColorValues.Accent4 }));
            series.PrependChild(new C.DataPoint(
                new C.Index { Val = 0U },
                new C.ChartShapeProperties(
                    new A.SolidFill(
                        new A.SchemeColor { Val = A.SchemeColorValues.Accent4 }))));

            PowerPointPackageFixture.WriteChartSpace(chart, markup);
            Assert.True(chart.TryGetOfficeSnapshot(out OfficeChartSnapshot snapshot));
            OfficeSeries bubble = Assert.Single(snapshot.Data.Series);
            Assert.Equal(OfficeColor.Parse("#2468AC"), bubble.Color);
            Assert.Equal(OfficeColor.Parse("#97531B"), bubble.MarkerOutlineColor);
            Assert.Equal(OfficeColor.Parse("#97531B"),
                Assert.Single(bubble.PointColors!));
            Assert.True(chart.TryGetSnapshot(out PowerPointChartSnapshot nativeSnapshot));
            Assert.Equal(OfficeColor.Parse("#2468AC"),
                Assert.Single(nativeSnapshot.Data.Series).Color);

            seriesProperties.GetFirstChild<A.SolidFill>()!.SchemeColor!.Val =
                A.SchemeColorValues.PhColor;
            PowerPointPackageFixture.WriteChartSpace(chart, markup);
            Assert.False(chart.TryGetOfficeSnapshot(out _));
        }

        [Fact]
        public void BubbleChart_RejectsBubbleSizeLabelsAndShapeEffects() {
            using PowerPointDocument presentation =
                PowerPointDocument.Create(new MemoryStream());
            PowerPointChart chart = presentation.AddSlide().AddChart(
                OfficeChartType.Bubble,
                CreateBubbleData(
                    new[] { 1D },
                    new[] { 2D },
                    new[] { 4D },
                    seriesColor: OfficeColor.Parse("#112233")));
            chart.DataLabels(showValue: false);
            C.ChartSpace markup = PowerPointPackageFixture.ReadChartSpace(chart);
            C.BubbleChart nativeChart = markup.Descendants<C.BubbleChart>().Single();
            C.DataLabels labels = nativeChart.GetFirstChild<C.DataLabels>()!;
            labels.GetFirstChild<C.ShowValue>()!.Val = true;
            PowerPointPackageFixture.WriteChartSpace(chart, markup);
            Assert.False(chart.TryGetOfficeSnapshot(out _));

            labels.GetFirstChild<C.ShowValue>()!.Val = false;
            labels.GetFirstChild<C.ShowBubbleSize>()!.Val = true;
            PowerPointPackageFixture.WriteChartSpace(chart, markup);
            Assert.False(chart.TryGetOfficeSnapshot(out _));

            labels.GetFirstChild<C.ShowBubbleSize>()!.Val = false;
            PowerPointPackageFixture.WriteChartSpace(chart, markup);
            Assert.True(chart.TryGetOfficeSnapshot(out _));

            var customLabel = new C.DataLabel(
                new C.Index { Val = 0U },
                new C.ChartText(
                    new C.RichText(
                        new A.BodyProperties(),
                        new A.ListStyle(),
                        new A.Paragraph(
                            new A.Run(
                                new A.RunProperties { Language = "en-US" },
                                new A.Text { Text = "Custom" })))));
            labels.PrependChild(customLabel);
            PowerPointPackageFixture.WriteChartSpace(chart, markup);
            Assert.False(chart.TryGetOfficeSnapshot(out _));

            customLabel.InsertAfter(new C.Delete(),
                customLabel.GetFirstChild<C.Index>());
            PowerPointPackageFixture.WriteChartSpace(chart, markup);
            Assert.True(chart.TryGetOfficeSnapshot(out _));

            C.BubbleChartSeries series =
                nativeChart.Elements<C.BubbleChartSeries>().Single();
            C.ChartShapeProperties properties =
                series.GetFirstChild<C.ChartShapeProperties>()!;
            properties.Append(new A.EffectList(
                new A.Glow(new A.RgbColorModelHex { Val = "445566" }) {
                    Radius = 12700L
                }));
            PowerPointPackageFixture.WriteChartSpace(chart, markup);
            Assert.False(chart.TryGetOfficeSnapshot(out _));

            properties.RemoveAllChildren<A.EffectList>();
            var scene3D = new OpenXmlUnknownElement(
                "a", "scene3d",
                "http://schemas.openxmlformats.org/drawingml/2006/main");
            properties.Append(scene3D);
            PowerPointPackageFixture.WriteChartSpace(chart, markup);
            Assert.False(chart.TryGetOfficeSnapshot(out _));

            scene3D.Remove();
            var shape3D = new OpenXmlUnknownElement(
                "a", "sp3d",
                "http://schemas.openxmlformats.org/drawingml/2006/main");
            series.PrependChild(new C.DataPoint(
                new C.Index { Val = 0U },
                new C.ChartShapeProperties(shape3D)));
            PowerPointPackageFixture.WriteChartSpace(chart, markup);
            Assert.False(chart.TryGetOfficeSnapshot(out _));
        }

        private static OfficeChartData CreateBubbleData(IReadOnlyList<double> xValues,
            IReadOnlyList<double> yValues, IReadOnlyList<double> sizes,
            IReadOnlyList<OfficeColor?>? pointColors = null,
            OfficeColor? seriesColor = null,
            OfficeColor? markerOutlineColor = null,
            double? markerOutlineWidth = null,
            bool showMarkerOutline = true) =>
            new(xValues.Select(value => value.ToString(System.Globalization.CultureInfo.InvariantCulture)),
                new[] {
                    OfficeSeries.CreateBubble("Portfolio", xValues, yValues, sizes,
                        seriesColor, pointColors,
                        showInLegend: true,
                        markerOutlineColor: markerOutlineColor,
                        markerOutlineWidth: markerOutlineWidth is double markerOutlineWidthPoints97493 ? global::OfficeIMO.OfficeLength.Points(markerOutlineWidthPoints97493) : (global::OfficeIMO.OfficeLength?)null,
                        showMarkerOutline: showMarkerOutline)
                });
    }
}
