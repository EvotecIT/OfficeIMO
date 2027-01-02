using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Presentation;
using OfficeIMO.PowerPoint;
using Xunit;
using A = DocumentFormat.OpenXml.Drawing;

namespace OfficeIMO.Tests {
    public class PowerPointTableEnhancementsTests {
        [Fact]
        public void SetRowHeightsEvenly_UsesTableHeight() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".pptx");
            try {
                using PowerPointDocument presentation = PowerPointDocument.Create(filePath);
                PowerPointSlide slide = presentation.AddSlide();
                PowerPointTable table = slide.AddTable(3, 2, new PowerPointTableOptions { Left = global::OfficeIMO.OfficeLength.Emus(0), Top = global::OfficeIMO.OfficeLength.Emus(0), Width = global::OfficeIMO.OfficeLength.Emus(4000), Height = global::OfficeIMO.OfficeLength.Emus(9000) });

                table.RowHeightsEvenly();

                Assert.Equal(3000, (table.GetRowHeight(0)).ToEmus());
                Assert.Equal(3000, (table.GetRowHeight(1)).ToEmus());
                Assert.Equal(3000, (table.GetRowHeight(2)).ToEmus());
            } finally {
                if (File.Exists(filePath)) {
                    File.Delete(filePath);
                }
            }
        }

        [Fact]
        public void ANewTableSizeScalesColumnsAndRowsAndANewPositionKeepsThem() {
            using PowerPointDocument presentation = PowerPointDocument.Create(new MemoryStream());
            PowerPointTable table = presentation.AddSlide().AddTable(3, 3, new PowerPointTableOptions { Width = OfficeLength.Emus(4000), Height = OfficeLength.Emus(3000) });
            table.ColumnWidths(OfficeLength.Emus(2000), OfficeLength.Emus(1000), OfficeLength.Emus(1000));

            table.Bounds = new OfficeRect(OfficeLength.Emus(10), OfficeLength.Emus(20), OfficeLength.Emus(2001), OfficeLength.Emus(1000));
            long[] columns = table.Columns.Select(column => column.Width!.Value.ToEmus()).ToArray();
            long[] rows = table.Rows.Select(row => row.Height!.Value.ToEmus()).ToArray();

            Assert.Equal(2001, columns.Sum());
            Assert.Equal(1000, rows.Sum());
            Assert.InRange(columns[0], 1000, 1001);
            Assert.All(rows, height => Assert.InRange(height, 333, 334));

            table.Bounds = new OfficeRect(OfficeLength.Emus(500), OfficeLength.Emus(600), table.Width, table.Height);
            Assert.Equal(columns, table.Columns.Select(column => column.Width!.Value.ToEmus()));
            Assert.Equal(rows, table.Rows.Select(row => row.Height!.Value.ToEmus()));
        }

        [Fact]
        public void AddTable_InitializesRowHeightsFromRequestedHeight() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".pptx");
            try {
                using PowerPointDocument presentation = PowerPointDocument.Create(filePath);
                PowerPointSlide slide = presentation.AddSlide();
                PowerPointTable table = slide.AddTable(3, 2, new PowerPointTableOptions { Left = global::OfficeIMO.OfficeLength.Emus(0), Top = global::OfficeIMO.OfficeLength.Emus(0), Width = global::OfficeIMO.OfficeLength.Emus(4000), Height = global::OfficeIMO.OfficeLength.Emus(9000) });

                Assert.Equal(3000, (table.GetRowHeight(0)).ToEmus());
                Assert.Equal(3000, (table.GetRowHeight(1)).ToEmus());
                Assert.Equal(3000, (table.GetRowHeight(2)).ToEmus());
            } finally {
                if (File.Exists(filePath)) {
                    File.Delete(filePath);
                }
            }
        }

        [Fact]
        public void SetRowHeightsByRatio_UsesTableHeight() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".pptx");
            try {
                using PowerPointDocument presentation = PowerPointDocument.Create(filePath);
                PowerPointSlide slide = presentation.AddSlide();
                PowerPointTable table = slide.AddTable(2, 1, new PowerPointTableOptions { Left = global::OfficeIMO.OfficeLength.Emus(0), Top = global::OfficeIMO.OfficeLength.Emus(0), Width = global::OfficeIMO.OfficeLength.Emus(4000), Height = global::OfficeIMO.OfficeLength.Emus(9000) });

                table.RowHeightsByRatio(1, 2);

                Assert.Equal(3000, (table.GetRowHeight(0)).ToEmus());
                Assert.Equal(6000, (table.GetRowHeight(1)).ToEmus());
            } finally {
                if (File.Exists(filePath)) {
                    File.Delete(filePath);
                }
            }
        }

        [Fact]
        public void TableSizeGetters_ReturnUnits() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".pptx");
            try {
                using PowerPointDocument presentation = PowerPointDocument.Create(filePath);
                PowerPointSlide slide = presentation.AddSlide();
                PowerPointTable table = slide.AddTable(1, 1, new PowerPointTableOptions { Left = global::OfficeIMO.OfficeLength.Emus(0), Top = global::OfficeIMO.OfficeLength.Emus(0), Width = global::OfficeIMO.OfficeLength.Emus(4000), Height = global::OfficeIMO.OfficeLength.Emus(2000) });

                table.ColumnWidth(0,global::OfficeIMO.OfficeLength.Points(72));
                table.RowHeight(0,global::OfficeIMO.OfficeLength.Centimeters(1.0));

                Assert.Equal(72, (table.GetColumnWidth(0)).ToPoints(), 3);
                Assert.Equal(1.0, (table.GetRowHeight(0)).ToCentimeters(), 3);
            } finally {
                if (File.Exists(filePath)) {
                    File.Delete(filePath);
                }
            }
        }

        [Fact]
        public void SetCellAlignment_AppliesToRange() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".pptx");
            try {
                using PowerPointDocument presentation = PowerPointDocument.Create(filePath);
                PowerPointSlide slide = presentation.AddSlide();
                PowerPointTable table = slide.AddTable(2, 2, new PowerPointTableOptions { Left = global::OfficeIMO.OfficeLength.Emus(0), Top = global::OfficeIMO.OfficeLength.Emus(0), Width = global::OfficeIMO.OfficeLength.Emus(4000), Height = global::OfficeIMO.OfficeLength.Emus(3000) });

                table.CellAlignment(OfficeAlignment.Center, OfficeTextVerticalAlignment.Center,
                    startRow: 0, endRow: 0, startColumn: 0, endColumn: 1);

                Assert.Equal(OfficeAlignment.Center, table.GetCell(0, 0).HorizontalAlignment);
                Assert.Equal(OfficeAlignment.Center, table.GetCell(0, 1).HorizontalAlignment);
                Assert.Null(table.GetCell(1, 0).HorizontalAlignment);
            } finally {
                if (File.Exists(filePath)) {
                    File.Delete(filePath);
                }
            }
        }

        [Fact]
        public void SetCellPaddingCm_AppliesToAllCells() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".pptx");
            try {
                using PowerPointDocument presentation = PowerPointDocument.Create(filePath);
                PowerPointSlide slide = presentation.AddSlide();
                PowerPointTable table = slide.AddTable(1, 2, new PowerPointTableOptions { Left = global::OfficeIMO.OfficeLength.Emus(0), Top = global::OfficeIMO.OfficeLength.Emus(0), Width = global::OfficeIMO.OfficeLength.Emus(4000), Height = global::OfficeIMO.OfficeLength.Emus(2000) });

                table.CellPadding(global::OfficeIMO.OfficeLength.Centimeters(0.5), global::OfficeIMO.OfficeLength.Centimeters(0.5), global::OfficeIMO.OfficeLength.Centimeters(0.5), global::OfficeIMO.OfficeLength.Centimeters(0.5));

                PowerPointTableCell cell = table.GetCell(0, 0);
                Assert.Equal(0.5, cell.PaddingLeft!.Value.ToCentimeters(), 3);
                Assert.Equal(0.5, cell.PaddingTop!.Value.ToCentimeters(), 3);
                Assert.Equal(0.5, cell.PaddingRight!.Value.ToCentimeters(), 3);
                Assert.Equal(0.5, cell.PaddingBottom!.Value.ToCentimeters(), 3);
            } finally {
                if (File.Exists(filePath)) {
                    File.Delete(filePath);
                }
            }
        }

        [Fact]
        public void SetCellBorders_AppliesToAllCells() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".pptx");
            try {
                using PowerPointDocument presentation = PowerPointDocument.Create(filePath);
                PowerPointSlide slide = presentation.AddSlide();
                PowerPointTable table = slide.AddTable(1, 1, new PowerPointTableOptions { Left = global::OfficeIMO.OfficeLength.Emus(0), Top = global::OfficeIMO.OfficeLength.Emus(0), Width = global::OfficeIMO.OfficeLength.Emus(4000), Height = global::OfficeIMO.OfficeLength.Emus(2000) });

                table.CellBorders(PowerPointTableCellBorders.All, OfficeColor.Parse("FF0000"), width: global::OfficeIMO.OfficeLength.Points(1));

                Assert.Equal(OfficeColor.Parse("FF0000"), table.GetCell(0, 0).BorderColor);
            } finally {
                if (File.Exists(filePath)) {
                    File.Delete(filePath);
                }
            }
        }

        [Fact]
        public void SetCellBorders_WithDash_WritesPresetDash() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".pptx");
            try {
                using (PowerPointDocument presentation = PowerPointDocument.Create(filePath)) {
                    PowerPointSlide slide = presentation.AddSlide();
                    PowerPointTable table = slide.AddTable(1, 1, new PowerPointTableOptions { Left = global::OfficeIMO.OfficeLength.Emus(0), Top = global::OfficeIMO.OfficeLength.Emus(0), Width = global::OfficeIMO.OfficeLength.Emus(4000), Height = global::OfficeIMO.OfficeLength.Emus(2000) });

                    table.CellBorders(PowerPointTableCellBorders.All, OfficeColor.Parse("FF0000"), width: global::OfficeIMO.OfficeLength.Points(1),
                        dash: OfficeStrokeDashStyle.Dash);
                    presentation.Save();
                }

                using (PresentationDocument document = PresentationDocument.Open(filePath, false)) {
                    SlidePart slidePart = document.PresentationPart!.SlideParts.First();
                    GraphicFrame frame = slidePart.Slide.CommonSlideData!.ShapeTree!.Elements<GraphicFrame>().First();
                    A.Table table = frame.Graphic!.GraphicData!.GetFirstChild<A.Table>()!;
                    A.TableCell cell = table.Elements<A.TableRow>().First().Elements<A.TableCell>().First();
                    A.PresetDash? dash = cell.TableCellProperties?.LeftBorderLineProperties?
                        .GetFirstChild<A.PresetDash>();
                    Assert.Equal(A.PresetLineDashValues.Dash, dash?.Val?.Value);
                }
            } finally {
                if (File.Exists(filePath)) {
                    File.Delete(filePath);
                }
            }
        }
    }
}
