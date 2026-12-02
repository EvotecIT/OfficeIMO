using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.LegacyPpt;
using OfficeIMO.PowerPoint.LegacyPpt.Capabilities;
using OfficeIMO.PowerPoint.LegacyPpt.Model;
using Xunit;
using A = DocumentFormat.OpenXml.Drawing;
using P = DocumentFormat.OpenXml.Presentation;

namespace OfficeIMO.Tests {
    public class PowerPointLegacyPptTableWriteTests {
        [Fact]
        public void NativeWriter_RoundTripsExplicitNoFillTableCell() {
            using var source = PowerPointDocument.Create();
            source.SlideSize.SetSize(OfficeIMO.OfficeLength.Points(180),OfficeIMO.OfficeLength.Points(100));
            var slide = source.AddSlide(PowerPointSlideLayoutType.Blank);
            slide.BackgroundColor = OfficeColor.Parse("FFFF00");
            var table = slide.AddTable(1,2,global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(120),global::OfficeIMO.OfficeLength.Points(48));
            table.GetCell(0, 0).NoFill = true;
            table.GetCell(0, 1).FillColor = OfficeColor.Parse("FF0000");
            Assert.True(source.AnalyzeLegacyPptWrite().CanWrite);
            byte[] bytes = source.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            var legacy = LegacyPptDocument.Load(bytes);
            var native = Assert.Single(Assert.Single(legacy.Slides).Shapes, shape => shape.Kind == LegacyPptShapeKind.Table).Table!;
            Assert.False(Assert.Single(native.Cells, cell => cell.Row == 0 && cell.Column == 0).SourceShape.Style.FillEnabled);
            using var input = new MemoryStream(bytes);
            using var reopened = PowerPointDocument.Load(input);
            var projected = Assert.Single(reopened.Slides[0].Tables);
            Assert.True(projected.GetCell(0, 0).NoFill);
            Assert.Equal(OfficeColor.Parse("FF0000"), projected.GetCell(0, 1).FillColor);
            Assert.True(OfficePngReader.TryDecode(reopened.Slides[0].ToImage(OfficeImageExportFormat.Png).Bytes, out var image));
            Assert.Equal(OfficeColor.Yellow, image!.GetPixel(32, 32));
            Assert.Equal(OfficeColor.Red, image.GetPixel(92, 32));
            Assert.Empty(reopened.ValidateWithSchema());
        }

        [Fact]
        public void NativeWriter_RoundTripsEditableTableCellsAndLinks() {
            byte[] bytes;
            using (PowerPointDocument source = PowerPointDocument.Create()) {
                PowerPointTable sourceTable = source
                    .AddSlide(PowerPointSlideLayoutType.Blank)
                    .AddTable(3,3,PowerPointTableStylePreset.Default,                        global::OfficeIMO.OfficeLength.Points(24D),                        global::OfficeIMO.OfficeLength.Points(36D),                        global::OfficeIMO.OfficeLength.Points(300D),                        global::OfficeIMO.OfficeLength.Points(144D));
                sourceTable.GetCell(0, 0).Text = "Region";
                sourceTable.GetCell(0, 1).Text = "Revenue";
                sourceTable.GetCell(0, 1).Paragraphs[0].Runs[0].SetHyperlink(
                    "https://example.com/revenue");
                sourceTable.GetCell(0, 2).Text = "Plan";
                sourceTable.GetCell(1, 0).Text = "North";
                sourceTable.GetCell(1, 1).Text = "120";
                sourceTable.GetCell(1, 1).FillColor = OfficeColor.Parse("DBEAFE");
                sourceTable.GetCell(1, 2).Text = "110";
                sourceTable.GetCell(2, 0).Text = "Total";
                sourceTable.GetCell(2, 1).Text = "230";
                sourceTable.GetCell(2, 2).Text = "220";
                sourceTable.FirstRow = true;
                sourceTable.LastRow = true;
                sourceTable.FirstColumn = false;
                sourceTable.LastColumn = true;
                sourceTable.BandedRows = true;
                sourceTable.BandedColumns = false;
                sourceTable.SetCellBorders(PowerPointTableCellBorders.All,
                    OfficeColor.Parse("C1121F"), width: global::OfficeIMO.OfficeLength.Points(1.75D));

                LegacyPptWritePreflightReport preflight = source
                    .AnalyzeLegacyPptWrite();
                Assert.True(preflight.CanWrite);
                Assert.DoesNotContain(preflight.Findings, candidate =>
                    candidate.Code == "PPT-WRITE-TABLE-CONVERTED");
                bytes = source.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            }

            LegacyPptDocument legacy = LegacyPptDocument.Load(bytes);
            Assert.Empty(legacy.BlipStoreEntries);
            LegacyPptShape native = Assert.Single(
                Assert.Single(legacy.Slides).Shapes,
                shape => shape.Kind == LegacyPptShapeKind.Table);
            Assert.NotNull(native.Table);
            Assert.Equal(3, native.Table!.Rows);
            Assert.Equal(3, native.Table.Columns);
            Assert.Contains(native.Table.Cells,
                cell => cell.SourceShape.Text == "230");
            Assert.True(native.Table.FirstRow);
            Assert.True(native.Table.LastRow);
            Assert.False(native.Table.FirstColumn);
            Assert.True(native.Table.LastColumn);
            Assert.True(native.Table.BandedRows);
            Assert.False(native.Table.BandedColumns);
            LegacyPptTableCell nativeCell = Assert.Single(
                native.Table.Cells, cell => cell.Row == 1
                    && cell.Column == 1);
            Assert.Equal("C1121F", nativeCell.LeftBorder?.Color);
            Assert.Equal(1.75D,
                nativeCell.LeftBorder?.WidthPoints ?? 0D, 3);

            using var input = new MemoryStream(bytes, writable: false);
            using PowerPointDocument projected = PowerPointDocument.Load(
                input);
            PowerPointTable table = Assert.Single(projected.Slides[0].Tables);
            Assert.Equal("Region", table.GetCell(0, 0).Text);
            Assert.Equal("230", table.GetCell(2, 1).Text);
            Assert.Equal(OfficeColor.Parse("DBEAFE"), table.GetCell(1, 1).FillColor);
            Assert.Equal(new Uri("https://example.com/revenue"),
                table.GetCell(0, 1).Paragraphs[0].Runs[0].Hyperlink);
            Assert.True(table.FirstRow);
            Assert.True(table.LastRow);
            Assert.False(table.FirstColumn);
            Assert.True(table.LastColumn);
            Assert.True(table.BandedRows);
            Assert.False(table.BandedColumns);
            A.LeftBorderLineProperties? leftBorder = table.GetCell(1, 1)
                .ReadFixtureCell().TableCellProperties?.LeftBorderLineProperties;
            Assert.Equal(OfficeColor.Parse("C1121F"), table.GetCell(1, 1).BorderColor);
            Assert.Equal((int)Math.Round(1.75D * 12700D),
                leftBorder?.Width?.Value);
            Assert.Empty(projected.Slides[0].Images);
            Assert.Empty(projected.ValidateWithSchema());
        }

        [Fact]
        public void NativeWriter_BlocksMergedCellsInsteadOfFlatteningThem() {
            using PowerPointDocument source = PowerPointDocument.Create();
            PowerPointTable table = source.AddSlide().AddTable(2,2);
            table.MergeCells(0, 0, 0, 1);

            LegacyPptWriteFinding finding = Assert.Single(
                source.AnalyzeLegacyPptWrite().Findings,
                candidate => candidate.Code == "ppt-write-table");
            Assert.Equal(LegacyPptFeature.Tables, finding.Feature);
            Assert.Contains("Merged", finding.Description);
            Assert.Throws<NotSupportedException>(() => source.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt }));

            byte[] converted = source.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt,
                    LossPolicy = OfficeConversionLossPolicy.Allow
                });
            using var input = new MemoryStream(converted, writable: false);
            using PowerPointDocument reopened =
                PowerPointDocument.Load(input);
            Assert.Empty(reopened.Slides[0].Tables);
            Assert.Single(reopened.Slides[0].Images);
        }

        [Fact]
        public void NativeWriter_BlocksConflictingSharedTableBorders() {
            using PowerPointDocument source = PowerPointDocument
                .Create();
            PowerPointTable table = source.AddSlide().AddTable(1,2);
            table.GetCell(0, 0).SetBorders(PowerPointTableCellBorders.Right,
                OfficeColor.Parse("C1121F"), width: global::OfficeIMO.OfficeLength.Points(1.25D));
            table.GetCell(0, 1).SetBorders(PowerPointTableCellBorders.Left,
                OfficeColor.Parse("2563EB"), width: global::OfficeIMO.OfficeLength.Points(2D));

            LegacyPptWriteFinding finding = Assert.Single(
                source.AnalyzeLegacyPptWrite().Findings,
                candidate => candidate.Code == "ppt-write-table");

            Assert.Equal(LegacyPptFeature.Tables, finding.Feature);
            Assert.Contains("shared vertical edge", finding.Description,
                StringComparison.Ordinal);
            Assert.Throws<NotSupportedException>(() => source.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt }));
        }

        [Fact]
        public void NativeWriter_RoundTripsExplicitInvisibleTableBorders() {
            byte[] bytes;
            using (PowerPointDocument source =
                   PowerPointDocument.Create()) {
                PowerPointTable table = source.AddSlide().AddTable(1,1);
                table.SetCellBorders(PowerPointTableCellBorders.All, OfficeColor.Parse("2563EB"), global::OfficeIMO.OfficeLength.Points(1.25D));
                PowerPointTableCell cell = table.GetCell(0, 0);
                A.TableCellProperties properties = cell.ReadFixtureCell().TableCellProperties!;
                properties.LeftBorderLineProperties =
                    new A.LeftBorderLineProperties(new A.NoFill());
                cell.SetFixtureCellProperties(properties);
                bytes = source.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            }

            LegacyPptDocument legacy = LegacyPptDocument.Load(bytes);
            LegacyPptTableCell nativeCell = Assert.Single(Assert.Single(
                legacy.Slides).Shapes, shape =>
                shape.Kind == LegacyPptShapeKind.Table).Table!.Cells.Single();
            Assert.True(nativeCell.LeftBorder.HasValue);
            Assert.False(nativeCell.LeftBorder.Value.IsVisible);
            Assert.True(nativeCell.TopBorder?.IsVisible);

            using var input = new MemoryStream(bytes, writable: false);
            using PowerPointDocument projected =
                PowerPointDocument.Load(input);
            A.TableCellProperties projectedProperties = Assert.Single(
                projected.Slides[0].Tables).GetCell(0, 0).ReadFixtureCell()
                .TableCellProperties!;
            Assert.NotNull(projectedProperties.LeftBorderLineProperties?
                .GetFirstChild<A.NoFill>());
            Assert.NotNull(projectedProperties.TopBorderLineProperties?
                .GetFirstChild<A.SolidFill>());
            Assert.Empty(projected.ValidateWithSchema());
        }

        [Fact]
        public void StaticTableRasterizationRejectsExcessiveRowCountBeforeMatrices() {
            using PowerPointDocument source = PowerPointDocument.Create();
            PowerPointTable table = source.AddSlide().AddTable(4097,1);

            bool rendered = PowerPointSlideImageRenderer.TryCreateTableDrawing(
                table, out _, out string? reason);

            Assert.False(rendered);
            Assert.Contains("limit", reason, StringComparison.OrdinalIgnoreCase);
        }
    }
}
