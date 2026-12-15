using DocumentFormat.OpenXml.Drawing;
using DocumentFormat.OpenXml.Drawing.Wordprocessing;
using OfficeIMO.Word;
using Xunit;
using C = DocumentFormat.OpenXml.Drawing.Charts;
using DW = DocumentFormat.OpenXml.Drawing.Wordprocessing;
using WP14 = DocumentFormat.OpenXml.Office2010.Word.Drawing;
using OfficeIMO.TestSupport.OpenXml;
using OfficeIMO.Drawing;

namespace OfficeIMO.Tests {
    public partial class Word {
        [Fact]
        public void ImportedChart_UpdatesDataTitleAndFrameAcrossReload() {
            string filePath = System.IO.Path.Combine(_directoryWithFiles, "Chart.ImportedMutation.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                AddLayoutChart(document, "Original", new[] { "A", "B", "C" }, new[] { 1d, 2d, 3d });
                document.Save();
            }

            using (WordDocument document = WordDocument.Load(filePath)) {
                WordChart imported = Assert.Single(document.Charts);

                imported.Title("Imported mutation");
                imported.UpdateData(new OfficeIMO.OfficeChartData(new[] { "North", "South", "West" },
                    new[] { new OfficeIMO.OfficeSeries("After", new[] { 10.5, 20.25, 30.75 }) }));
                imported.Size(OfficeIMO.OfficeLength.Pixels(320),OfficeIMO.OfficeLength.Pixels(180));

                Assert.True(imported.TryGetSnapshot(out WordChartInfo snapshot));
                Assert.Equal("Imported mutation", snapshot.Title);
                Assert.Equal(new[] { "North", "South", "West" }, snapshot.Data.Categories);
                WordChartSeries series = Assert.Single(snapshot.Data.Series);
                Assert.Equal("After", series.Name);
                Assert.Equal(new[] { 10.5, 20.25, 30.75 }, series.Values);
                Assert.Equal(240D, snapshot.WidthPoints, 6);
                Assert.Equal(135D, snapshot.HeightPoints, 6);
                document.Save();
            }

            using WordDocument reloaded = WordDocument.Load(filePath);
            WordChart persisted = Assert.Single(reloaded.Charts);
            Assert.True(persisted.TryGetSnapshot(out WordChartInfo persistedSnapshot));
            Assert.Equal("Imported mutation", persistedSnapshot.Title);
            Assert.Equal(WordChartSnapshotKind.ClusteredColumn, persistedSnapshot.ChartKind);
            Assert.Equal(new[] { "North", "South", "West" }, persistedSnapshot.Data.Categories);
            Assert.Equal(new[] { 10.5, 20.25, 30.75 }, Assert.Single(persistedSnapshot.Data.Series).Values);
            C.BarChart bar = WordChartXml.Read(persisted).GetFirstChild<C.Chart>()!.PlotArea!.GetFirstChild<C.BarChart>()!;
            Assert.Equal(C.BarDirectionValues.Column, bar.BarDirection!.Val!.Value);
            Assert.Empty(reloaded.ValidateDocument());
        }

        [Fact]
        public void UpdateData_RejectsChartsWithoutAPlotGroupBeforeChangingThem() {
            using WordDocument document = WordDocument.Create();
            WordChart chart = AddLayoutChart(document, "Unknown", new[] { "A" }, new[] { 1d });
            WordChartXml.Edit(document, chart, space => {
                C.PlotArea plot = space.GetFirstChild<C.Chart>()!.PlotArea!;
                plot.RemoveAllChildren<C.BarChart>();
            });
            string before = WordChartXml.Read(chart).OuterXml;

            Assert.Throws<NotSupportedException>(() => chart.UpdateData(new OfficeIMO.OfficeChartData(new[] { "B" },
                new[] { new OfficeIMO.OfficeSeries("Values", new[] { 2d }) })));
            Assert.Equal(before, WordChartXml.Read(chart).OuterXml);
        }

        [Fact]
        public void AnchoredChart_IsDiscoveredSizedAndReportedAsPackageGeometry() {
            string filePath = System.IO.Path.Combine(_directoryWithFiles, "Chart.AnchoredLayout.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                WordChart chart = AddLayoutChart(document, "Anchored", new[] { "A", "B" }, new[] { 1d, 2d });
                ConvertChartToPageAnchor(document, chart, 36, 72);
                EditChartDrawing(document, chart, drawing => {
                    DW.Anchor anchor = drawing.Anchor!;
                    anchor.Append(new WP14.RelativeWidth(
                        new WP14.PercentageWidth("50000")) {
                        ObjectId = WP14.SizeRelativeHorizontallyValues.Page
                    });
                    anchor.Append(new WP14.RelativeHeight(
                        new WP14.PercentageHeight("50000")) {
                        RelativeFrom = WP14.SizeRelativeVerticallyValues.Page
                    });
                });

                Assert.True(chart.TryGetLayoutSnapshot(out WordDrawingLayoutInfo layout));
                Assert.Equal(WordDrawingPlacementKind.Anchored, layout.Placement);
                Assert.Equal("page", layout.HorizontalRelativeFrom);
                Assert.Equal("page", layout.VerticalRelativeFrom);
                Assert.Equal(36D, layout.HorizontalOffsetPoints!.Value, 6);
                Assert.Equal(72D, layout.VerticalOffsetPoints!.Value, 6);
                Assert.Equal(WordTextWrapping.Square, layout.Wrap);
                chart.Size(OfficeIMO.OfficeLength.Pixels(400),OfficeIMO.OfficeLength.Pixels(200));
                DW.Anchor resized = ReadChartDrawing(chart).Anchor!;
                Assert.Null(resized.GetFirstChild<WP14.RelativeWidth>());
                Assert.Null(resized.GetFirstChild<WP14.RelativeHeight>());
                document.Save();
            }

            using WordDocument reloaded = WordDocument.Load(filePath);
            WordChart imported = Assert.Single(reloaded.Charts);
            Assert.True(imported.TryGetLayoutSnapshot(out WordDrawingLayoutInfo persisted));
            Assert.Equal(WordDrawingPlacementKind.Anchored, persisted.Placement);
            Assert.Equal(300D, persisted.WidthPoints, 6);
            Assert.Equal(150D, persisted.HeightPoints, 6);
            Assert.True(imported.TryGetSnapshot(out WordChartInfo chartSnapshot));
            Assert.Equal(300D, chartSnapshot.WidthPoints, 6);
            Assert.Empty(reloaded.ValidateDocument());
        }

        [Fact]
        public void ShapeAndSmartArt_UseTheSharedPersistedLayoutEvidence() {
            using WordDocument document = WordDocument.Create();
            WordShape shape = WordShape.AddDrawingShape(document.AddParagraph("shape"), OfficePresetShapeType.Rectangle, OfficeIMO.OfficeLength.Points(80), OfficeIMO.OfficeLength.Points(40), OfficeIMO.OfficeLength.Points(18), OfficeIMO.OfficeLength.Points(27));
            WordSmartArt smartArt = document.AddSmartArt(WordSmartArtType.BasicProcess);

            Assert.True(shape.TryGetLayoutSnapshot(out WordDrawingLayoutInfo shapeLayout));
            Assert.Equal(WordDrawingPlacementKind.Anchored, shapeLayout.Placement);
            Assert.Equal(18D, shapeLayout.HorizontalOffsetPoints!.Value, 6);
            Assert.Equal(27D, shapeLayout.VerticalOffsetPoints!.Value, 6);
            Assert.Equal(WordTextWrapping.Square, shapeLayout.Wrap);

            Assert.True(smartArt.TryGetLayoutSnapshot(out WordDrawingLayoutInfo smartArtLayout));
            Assert.Equal(WordDrawingPlacementKind.Inline, smartArtLayout.Placement);
            Assert.Equal(432D, smartArtLayout.WidthPoints, 6);
            Assert.Equal(252D, smartArtLayout.HeightPoints, 6);
        }

        [Fact]
        public void AnchorPositionWithoutRelativeFrom_ReadsAsUnstated() {
            using WordDocument document = WordDocument.Create();
            WordChart chart = AddLayoutChart(document, "No reference", new[] { "A" }, new[] { 1d });
            ConvertChartToPageAnchor(document, chart, 300, 400);
            EditChartDrawing(document, chart, drawing => {
                drawing.Anchor!.HorizontalPosition!.RemoveAttribute("relativeFrom", string.Empty);
            });

            Assert.True(chart.TryGetLayoutSnapshot(out WordDrawingLayoutInfo layout));
            Assert.Null(layout.HorizontalRelativeFrom);
            Assert.Equal("page", layout.VerticalRelativeFrom);
            Assert.Equal(300D, layout.HorizontalOffsetPoints!.Value, 6);
        }

        [Fact]
        public void ImportedSimplePositionAnchor_UsesPageCoordinatesInsteadOfPositionPlaceholders() {
            string filePath = System.IO.Path.Combine(_directoryWithFiles, "Chart.SimplePositionLayout.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                WordChart chart = AddLayoutChart(document, "Simple position", new[] { "A" }, new[] { 1d });
                ConvertChartToPageAnchor(document, chart, 300, 400);
                EditChartDrawing(document, chart, drawing => {
                    DW.Anchor anchor = drawing.Anchor!;
                    anchor.SimplePos = true;
                    anchor.SimplePosition!.X = (long)(21D * 12700D);
                    anchor.SimplePosition.Y = (long)(33D * 12700D);
                });

                Assert.True(chart.TryGetLayoutSnapshot(out WordDrawingLayoutInfo layout));
                Assert.True(layout.UsesSimplePosition);
                Assert.Equal("page", layout.HorizontalRelativeFrom);
                Assert.Equal("page", layout.VerticalRelativeFrom);
                Assert.Equal(21D, layout.HorizontalOffsetPoints!.Value, 6);
                Assert.Equal(33D, layout.VerticalOffsetPoints!.Value, 6);
                Assert.Null(layout.HorizontalAlignment);
                Assert.Null(layout.VerticalAlignment);
                document.Save();
            }

            using WordDocument reloaded = WordDocument.Load(filePath);
            WordChart imported = Assert.Single(reloaded.Charts);
            Assert.True(imported.TryGetLayoutSnapshot(out WordDrawingLayoutInfo persisted));
            Assert.True(persisted.UsesSimplePosition);
            Assert.Equal(21D, persisted.HorizontalOffsetPoints!.Value, 6);
            Assert.Equal(33D, persisted.VerticalOffsetPoints!.Value, 6);
            Assert.Empty(reloaded.ValidateDocument());
        }

        private static WordChart AddLayoutChart(WordDocument document, string title, string[] categories, double[] values) =>
            document.AddChart(OfficeIMO.OfficeChartType.ColumnClustered,
                new OfficeIMO.OfficeChartData(categories, new[] { new OfficeIMO.OfficeSeries("Series", values) }),
                new OfficeIMO.OfficeChartOptions { Title = title });

        private static DocumentFormat.OpenXml.Wordprocessing.Drawing ReadChartDrawing(WordChart chart) =>
            WordNodeXml.Read<DocumentFormat.OpenXml.Wordprocessing.Drawing>(chart.DrawingElement);

        private static void EditChartDrawing(WordDocument document, WordChart chart, Action<DocumentFormat.OpenXml.Wordprocessing.Drawing> edit) =>
            WordNodeXml.Edit(document, chart.DrawingElement, edit);

        private static void ConvertChartToPageAnchor(WordDocument document, WordChart chart, double leftPoints, double topPoints) =>
            EditChartDrawing(document, chart, drawing => ConvertDrawingToPageAnchor(drawing, leftPoints, topPoints));

        private static void ConvertDrawingToPageAnchor(DocumentFormat.OpenXml.Wordprocessing.Drawing drawing, double leftPoints, double topPoints) {
            Inline inline = drawing.Inline!;
            var anchor = new DW.Anchor {
                DistanceFromTop = 0U,
                DistanceFromBottom = 0U,
                DistanceFromLeft = 0U,
                DistanceFromRight = 0U,
                SimplePos = false,
                RelativeHeight = 5U,
                BehindDoc = false,
                Locked = false,
                LayoutInCell = true,
                AllowOverlap = true
            };
            anchor.Append(new SimplePosition { X = 0L, Y = 0L });
            anchor.Append(new HorizontalPosition(
                new PositionOffset(((long)(leftPoints * 12700D)).ToString(System.Globalization.CultureInfo.InvariantCulture))) {
                RelativeFrom = HorizontalRelativePositionValues.Page
            });
            anchor.Append(new VerticalPosition(
                new PositionOffset(((long)(topPoints * 12700D)).ToString(System.Globalization.CultureInfo.InvariantCulture))) {
                RelativeFrom = VerticalRelativePositionValues.Page
            });
            anchor.Append((Extent)inline.Extent!.CloneNode(true));
            anchor.Append((EffectExtent)inline.EffectExtent!.CloneNode(true));
            anchor.Append(new WrapSquare { WrapText = WrapTextValues.BothSides });
            anchor.Append((DocProperties)inline.DocProperties!.CloneNode(true));
            anchor.Append(inline.NonVisualGraphicFrameDrawingProperties != null
                ? (DW.NonVisualGraphicFrameDrawingProperties)inline.NonVisualGraphicFrameDrawingProperties.CloneNode(true)
                : new DW.NonVisualGraphicFrameDrawingProperties(new GraphicFrameLocks { NoChangeAspect = true }));
            anchor.Append((Graphic)inline.Graphic!.CloneNode(true));
            drawing.RemoveAllChildren();
            drawing.Append(anchor);
        }
    }
}
