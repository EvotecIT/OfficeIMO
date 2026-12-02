using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using Xunit;
using Xdr = DocumentFormat.OpenXml.Drawing.Spreadsheet;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Fact]
        public void Test_StructuralRows_RejectsCompleteDeletionOfPivotConsolidationSource() {
            using var created = ExcelDocument.Create(new MemoryStream());
            ExcelSheet source = CreatePivotSheet(created);
            source.Cell(5, 1).SetValue(1);
            source.Cell(6, 1).SetValue(2);
            using ExcelDocument document = SdkMarkupEdits.EditPivotAndLoad(created, "Data", part => {
                var rangeSet = new RangeSet { Sheet = "Data", Reference = "A5:A6" };
                part.PivotTableCacheDefinitionPart!.PivotCacheDefinition!.CacheSource = new CacheSource(
                    new Consolidation(
                        new RangeSets(rangeSet) { Count = 1U })) {
                    Type = SourceValues.Consolidation
                };
            });
            ExcelSheet sheet = document.GetSheet("Data");

            InvalidOperationException exception = Assert.Throws<InvalidOperationException>(
                () => sheet.DeleteRows(5, 2));

            Assert.Contains("complete consolidation source range", exception.Message);
            using (var snapshot = SdkPackageSnapshot.Open(document)) {
                Assert.Equal("A5:A6", SdkMarkupEdits.PivotPart(snapshot, "Data")
                    .PivotTableCacheDefinitionPart!.PivotCacheDefinition!.Descendants<RangeSet>().Single().Reference!.Value);
            }
            Assert.Equal(1, sheet.Cell(5, 1).GetValue<int>());
            Assert.Equal(2, sheet.Cell(6, 1).GetValue<int>());
        }

        [Fact]
        public void Test_StructuralRows_ShiftsOneCellEndMarkerByActualClampDelta() {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = CreateDrawingSheet(document);
            ReplaceWithTwoCellAnchor(
                sheet,
                fromRow: 4,
                toRow: 7,
                toRowOffset: "0",
                Xdr.EditAsValues.OneCell);

            sheet.DeleteRows(4, 2);

            Xdr.TwoCellAnchor anchor = SavedTwoCellAnchor(sheet);
            Assert.Equal("3", anchor.FromMarker!.RowId!.Text);
            Assert.Equal("6", anchor.ToMarker!.RowId!.Text);
        }

        [Fact]
        public void Test_StructuralRows_RemapsTwoCellEndpointInsideAffectedRow() {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = CreateDrawingSheet(document);
            ReplaceWithTwoCellAnchor(
                sheet,
                fromRow: 0,
                toRow: 4,
                toRowOffset: "1",
                Xdr.EditAsValues.TwoCell);

            sheet.InsertRows(5);

            Xdr.TwoCellAnchor anchor = SavedTwoCellAnchor(sheet);
            Assert.Equal("0", anchor.FromMarker!.RowId!.Text);
            Assert.Equal("5", anchor.ToMarker!.RowId!.Text);
            Assert.Equal("1", anchor.ToMarker.RowOffset!.Text);
        }

        private static ExcelSheet CreateDrawingSheet(ExcelDocument document) {
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Cell(1, 1).SetValue("Category");
            sheet.Cell(1, 2).SetValue("Value");
            sheet.Cell(2, 1).SetValue("One");
            sheet.Cell(2, 2).SetValue(1);
            sheet.AddChart(OfficeIMO.OfficeChartType.ColumnClustered, "A1:B2", new OfficeIMO.Excel.ExcelChartOptions { Row = 5, Column = 4 });
            return sheet;
        }

        /// <summary>The single two-cell anchor stored in the drawing of <paramref name="sheet"/>.</summary>
        private static Xdr.TwoCellAnchor SavedTwoCellAnchor(ExcelSheet sheet) =>
            Assert.Single(sheet.SdkWorksheetPart().DrawingsPart!.WorksheetDrawing!.Elements<Xdr.TwoCellAnchor>());

        /// <summary>
        /// Replaces the chart's one-cell anchor with a two-cell anchor in the engine's drawing part. Returns the anchor
        /// as written; read it back after an edit with <see cref="SavedTwoCellAnchor"/>.
        /// </summary>
        private static Xdr.TwoCellAnchor ReplaceWithTwoCellAnchor(
            ExcelSheet sheet,
            int fromRow,
            int toRow,
            string toRowOffset,
            Xdr.EditAsValues editAs) {
            OfficeIMO.Excel.OpenXml.ExcelPartRef drawingsPart = sheet.WorksheetPart.Drawings;
            Assert.True(drawingsPart.Exists);
            var drawing = new Xdr.WorksheetDrawing(System.Text.Encoding.UTF8.GetString(drawingsPart.ReadAllBytes()));
            Xdr.OneCellAnchor oneCellAnchor = Assert.Single(drawing.Elements<Xdr.OneCellAnchor>());
            var anchor = new Xdr.TwoCellAnchor(
                new Xdr.FromMarker(
                    new Xdr.ColumnId("3"),
                    new Xdr.ColumnOffset("0"),
                    new Xdr.RowId(fromRow.ToString()),
                    new Xdr.RowOffset("0")),
                new Xdr.ToMarker(
                    new Xdr.ColumnId("8"),
                    new Xdr.ColumnOffset("0"),
                    new Xdr.RowId(toRow.ToString()),
                    new Xdr.RowOffset(toRowOffset)),
                oneCellAnchor.GetFirstChild<Xdr.GraphicFrame>()!.CloneNode(true),
                new Xdr.ClientData()) {
                EditAs = editAs
            };
            oneCellAnchor.Remove();
            drawing.Append(anchor);
            drawingsPart.Feed(System.Text.Encoding.UTF8.GetBytes(drawing.OuterXml));
            return (Xdr.TwoCellAnchor)anchor.CloneNode(true);
        }
    }
}
