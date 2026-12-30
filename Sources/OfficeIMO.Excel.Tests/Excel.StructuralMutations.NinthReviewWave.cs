using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using Xunit;
using Xdr = DocumentFormat.OpenXml.Drawing.Spreadsheet;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Theory]
        [InlineData("allowed-edit")]
        public void Test_RangeMove_RejectsPartiallyIntersectingRangeMetadata(string kind) {
            using var document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Cell(1, 1).Value(1);
            sheet.Cell(1, 2).Value(2);
            switch (kind) {
                case "allowed-edit":
                    sheet.Protect();
                    sheet.SetAllowedEditRange("Inputs", new[] { "A1:B1" });
                    break;
            }

            InvalidOperationException exception = Assert.Throws<InvalidOperationException>(
                () => sheet.PlanMoveRange("A1", "D1"));

            Assert.Contains("range metadata", exception.Message, StringComparison.OrdinalIgnoreCase);
            Assert.Equal(1, sheet.Cell(1, 1).GetValue<int>());
            Assert.Equal(2, sheet.Cell(1, 2).GetValue<int>());
        }

        [Theory]
        [InlineData("B2:B10", "B2", "B4:B12|B4")]
        [InlineData("B1:B1048576", "B2", "B1:B1048576|B2")]
        [InlineData("A3:XFD3", "A3", "A3:XFD3|A3")]
        [InlineData("F1 B2:B10", "F1", "F1 B4:B12|F1")]
        public void Test_CellMoves_KeepSelectionsAndIgnoredErrorsTheyCoverInPart(string selected, string active, string below) {
            string start = selected + "|" + active;
            using var created = ExcelDocument.Create();
            ExcelSheet createdSheet = created.AddSheet("Data");
            for (int row = 1; row <= 10; row++) createdSheet.Cell(row, 2).Value(row);
            createdSheet.AddIgnoredErrorRegion(new[] { "B2:B10" }, ExcelIgnoredErrorKinds.NumberStoredAsText);
            using ExcelDocument document = SdkPackageSnapshot.EditAndLoad(created, package => {
                Worksheet worksheet = package.WorkbookPart!.WorksheetParts.Single().Worksheet!;
                worksheet.RemoveAllChildren<SheetViews>();
                worksheet.InsertBefore(new SheetViews(new SheetView(new Selection {
                    ActiveCell = active, SequenceOfReferences = new ListValue<StringValue> { InnerText = selected }
                }) { WorkbookViewId = 0U }), worksheet.GetFirstChild<SheetData>());
            });
            ExcelSheet sheet = document["Data"];

            sheet.PlanMoveRange("B2:B5", "D2").Apply();
            Assert.Equal(new[] { "B6:B10", "D2:D5" }, sheet.GetIgnoredErrorRegions().SelectMany(static region => region.Ranges));
            AssertSelection(start);
            Assert.Equal(1, sheet.Cell(2, 4).GetValue<int>() - 1);

            sheet.ClearIgnoredErrorRegions();
            sheet.InsertCells("A2:B3", ExcelCellShiftDirection.Right);
            AssertSelection(start);
            sheet.DeleteCells("A2:B3", ExcelCellShiftDirection.Left);
            AssertSelection(start);
            sheet.InsertCells("A2:B3", ExcelCellShiftDirection.Down);
            AssertSelection(below);
            sheet.DeleteCells("A2:B3", ExcelCellShiftDirection.Up);
            AssertSelection(start);

            // A row or column that is selected as a whole has no room to move, and stays selected.
            if (selected == "A3:XFD3") sheet.InsertColumns(2);
            else if (selected == "B1:B1048576") sheet.InsertRows(2);
            else return;
            Assert.Equal(6, sheet.Cell(selected == "A3:XFD3" ? 6 : 7, selected == "A3:XFD3" ? 3 : 2).GetValue<int>());
            using (SdkPackageSnapshot saved = SdkPackageSnapshot.Open(document)) {
                Assert.Equal(selected, saved.Worksheet("Data").Worksheet!.Descendants<Selection>().Single().SequenceOfReferences!.InnerText);
            }

            void AssertSelection(string expected) {
                using SdkPackageSnapshot saved = SdkPackageSnapshot.Open(document);
                Selection selection = saved.Worksheet("Data").Worksheet!.GetFirstChild<SheetViews>()!.Descendants<Selection>().Single();
                Assert.Equal(expected, selection.SequenceOfReferences!.InnerText + "|" + selection.ActiveCell!.Value);
            }
        }

        [Fact]
        public void Test_RangeMove_ReplacesDestinationLegacyAndThreadedComments() {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Cell(1, 1).Value("Legacy source");
            sheet.Cell(1, 2).Value("Threaded source");
            sheet.AddComment("A1", "Keep legacy", "Tester");
            sheet.AddComment("E1", "Replace legacy", "Tester");
            sheet.AddThreadedComment("B1", "Keep threaded", "Tester");
            sheet.AddThreadedComment("F1", "Replace threaded", "Tester");

            sheet.Range("A1:B1").MoveTo("E1");

            // The moved thread brings the note behind it.
            Assert.Equal(new[] { "E1", "F1" }, sheet.GetComments().Select(note => note.CellReference).OrderBy(cell => cell, StringComparer.Ordinal));
            ExcelCommentInfo legacy = sheet.FindComments(new ExcelCommentFilter { A1Range = "E1" }).Single();
            Assert.Equal("Keep legacy", legacy.Text);
            ExcelThreadedCommentInfo threaded = Assert.Single(sheet.GetThreadedComments());
            Assert.Equal("F1", threaded.CellReference);
            Assert.Equal("Keep threaded", threaded.Text);
            Assert.Single(sheet.SdkWorksheetPart().VmlDrawingParts);
            Assert.Empty(document.ValidateDocument());
        }

        [Fact]
        public void Test_MutationSnapshot_RestoresNamedSheetViews() {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("Data");
            SetRawNamedSheetViewFilter(sheet, "A1:B2");
            using var cancellation = new CancellationTokenSource();

            Assert.Throws<OperationCanceledException>(() => sheet.ApplyTransactionalMutation(_ => {
                SetRawNamedSheetViewFilter(sheet, "C1:D2");
                cancellation.Cancel();
            }, 0, new ExcelMutationPlanOptions(), cancellation.Token));

            Assert.Equal("A1:B2", SavedNamedSheetViewFilterRange(sheet));
        }

        [Fact]
        public void Test_ColumnAndCellEdits_HonorDrawingPlacementModes() {
            string lastColumn = (ExcelA1.MaxColumns - 1).ToString();
            using (ExcelDocument document = LoadSheetWithTwoCellChartAnchor(Xdr.EditAsValues.Absolute, lastColumn, lastColumn)) {
                ExcelSheet absoluteSheet = document["Data"];

                absoluteSheet.InsertColumnsTransactional(1);

                Assert.Equal((lastColumn, lastColumn), SavedTwoCellAnchorColumns(absoluteSheet));
            }

            using (ExcelDocument document = LoadSheetWithTwoCellChartAnchor(Xdr.EditAsValues.OneCell, "3", "8")) {
                ExcelSheet columnMoveOnlySheet = document["Data"];

                columnMoveOnlySheet.InsertColumnsTransactional(4);

                Assert.Equal(("4", "9"), SavedTwoCellAnchorColumns(columnMoveOnlySheet));
            }

            using (ExcelDocument document = LoadSheetWithTwoCellChartAnchor(Xdr.EditAsValues.OneCell, "3", "8")) {
                ExcelSheet cellMoveOnlySheet = document["Data"];

                cellMoveOnlySheet.InsertCells("D5", ExcelCellShiftDirection.Right);

                Assert.Equal(("4", "9"), SavedTwoCellAnchorColumns(cellMoveOnlySheet));
            }
        }

        private static ExcelDocument LoadSheetWithTwoCellChartAnchor(Xdr.EditAsValues editAs, string fromColumn, string toColumn) {
            using var created = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = created.AddSheet("Data");
            sheet.Cell(1, 1).Value("Category");
            sheet.Cell(1, 2).Value("Value");
            sheet.Cell(2, 1).Value("One");
            sheet.Cell(2, 2).Value(1);
            sheet.AddChart(OfficeIMO.OfficeChartType.ColumnClustered, "A1:B2", new OfficeIMO.Excel.ExcelChartOptions { Row = 5, Column = 4 });
            return SdkPackageSnapshot.EditAndLoad(created, package => {
                Xdr.WorksheetDrawing drawing = package.WorkbookPart!.WorksheetParts.Single().DrawingsPart!.WorksheetDrawing!;
                Xdr.OneCellAnchor oneCellAnchor = Assert.Single(drawing.Elements<Xdr.OneCellAnchor>());
                var anchor = new Xdr.TwoCellAnchor(
                    new Xdr.FromMarker(
                        new Xdr.ColumnId(fromColumn),
                        new Xdr.ColumnOffset("0"),
                        new Xdr.RowId("4"),
                        new Xdr.RowOffset("0")),
                    new Xdr.ToMarker(
                        new Xdr.ColumnId(toColumn),
                        new Xdr.ColumnOffset("0"),
                        new Xdr.RowId("7"),
                        new Xdr.RowOffset("0")),
                    oneCellAnchor.GetFirstChild<Xdr.GraphicFrame>()!.CloneNode(true),
                    new Xdr.ClientData()) {
                    EditAs = editAs
                };
                oneCellAnchor.Remove();
                drawing.Append(anchor);
            });
        }

        private static (string From, string To) SavedTwoCellAnchorColumns(ExcelSheet sheet) {
            Xdr.TwoCellAnchor anchor = Assert.Single(sheet.SdkWorksheetPart().DrawingsPart!.WorksheetDrawing!.Elements<Xdr.TwoCellAnchor>());
            return (anchor.FromMarker!.ColumnId!.Text, anchor.ToMarker!.ColumnId!.Text);
        }

        [Fact]
        public void Test_FileBackedCloneDestinationObservesCancellationDuringWrites() {
            using var destination = new MemoryStream();
            using var cancellation = new CancellationTokenSource();
            cancellation.Cancel();
            using var bounded = new ExcelBoundedSeekableStream(
                destination,
                maximumBytes: 1024,
                leaveOpen: true,
                cancellation.Token);

            Assert.Throws<OperationCanceledException>(() => bounded.WriteByte(1));
            Assert.Equal(0, destination.Length);
        }

        [Theory]
        [InlineData((ExcelIgnoredErrorKinds)512)]
        [InlineData(ExcelIgnoredErrorKinds.NumberStoredAsText | (ExcelIgnoredErrorKinds)512)]
        public void Test_IgnoredErrors_RejectUndefinedFlags(ExcelIgnoredErrorKinds errors) {
            using var document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Data");

            Assert.Throws<ArgumentOutOfRangeException>(() => sheet.AddIgnoredErrorRegion(new[] { "A1" }, errors));
            Assert.Empty(sheet.GetIgnoredErrorRegions());
        }

        [Fact]
        public void Test_FormulaDependencies_FilterWhitespaceSeparatedCellLikeFunctions() {
            using var document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Cell(1, 1).Value(10);
            sheet.Cell(1, 2).Formula("LOG10 (A1)");

            ExcelFormulaDependencyNode node = Assert.IsType<ExcelFormulaDependencyNode>(
                document.InspectFormulas().DependencyGraph.FindNode("Data", "B1"));

            Assert.Equal(new[] { "Data!A1" }, node.Dependencies);
            Assert.Empty(node.FormulaDependencies);
        }

        [Fact]
        public void Test_AutoFilterState_UsesTop10SchemaDefaults() {
            using var document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Range("A1:B2").AutoFilter();
            var worksheet = sheet.WorksheetMetadataRoot;
            AppendRawMarkup(worksheet.Child(worksheet.NamespaceId, "autoFilter"), new FilterColumn(new Top10 { Val = 5D }) { ColumnId = 0U });

            ExcelAutoFilterColumnInfo state = Assert.Single(Assert.Single(sheet.GetAutoFilters()).Columns);

            Assert.True(state.Top);
            Assert.False(state.Percent);
            Assert.Equal(5D, state.TopValue);
        }
    }
}
