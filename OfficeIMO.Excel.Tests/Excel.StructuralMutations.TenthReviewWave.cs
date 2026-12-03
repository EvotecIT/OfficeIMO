using System.Text;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using OfficeIMO.Excel.OpenXml;
using Xunit;
using X14 = DocumentFormat.OpenXml.Office2010.Excel;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Fact]
        public void Test_FormulaSyntaxTree_PreservesSpacedFunctionCallsAndLexicalBindings() {
            ExcelFormulaSyntaxTree references = ExcelFormulaSyntaxTree.Parse("=LOG10 (A1)+A1");

            Assert.Equal(2, references.Nodes.OfType<ExcelFormulaReferenceSyntax>().Count());
            Assert.Equal("=LOG10 (B1)+B1", references.Rewrite(reference => reference.Offset(0, 1)));

            ExcelFormulaSyntaxTree names = ExcelFormulaSyntaxTree.Parse(
                "=LET(Input,1,Input+TaxRate)+LAMBDA(Input,Input+TaxRate)(2)");
            string rewritten = names.RewriteNames(name =>
                string.Equals(name, "Input", StringComparison.OrdinalIgnoreCase) ? "RenamedInput" :
                string.Equals(name, "TaxRate", StringComparison.OrdinalIgnoreCase) ? "Rate2026" : name);

            Assert.Equal(
                "=LET(Input,1,Input+Rate2026)+LAMBDA(Input,Input+Rate2026)(2)",
                rewritten);
        }

        [Fact]
        public void Test_StructuralRows_EnforcesAffectedCellBudgetAndReportsAppliedCount() {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Cell(1, 1).SetValue("Header");
            sheet.Cell(2, 1).SetValue(10);
            sheet.Cell(3, 1).SetValue(20);

            InvalidOperationException exception = Assert.Throws<InvalidOperationException>(() =>
                sheet.PlanInsertRows(
                    2,
                    options: new ExcelMutationPlanOptions { MaximumAffectedCells = 1 }));

            Assert.Contains("MaximumAffectedCells", exception.Message, StringComparison.Ordinal);
            ExcelRowMutationPlan plan = sheet.PlanInsertRows(
                2,
                options: new ExcelMutationPlanOptions { MaximumAffectedCells = 2 });
            ExcelMutationResult result = plan.ApplyWithDiagnostics();
            Assert.Equal(2, result.AffectedCells);
        }

        [Fact]
        public void Test_ReferenceAlgebra_PreservesWholeRowAndWholeColumnKinds() {
            ExcelReference columns = ExcelReference.Parse("A:C");
            ExcelReference columnOverlap = columns.Intersect(ExcelReference.Parse("B:D"))!;
            ExcelReference columnUnion = columns.BoundingUnion(ExcelReference.Parse("B:D"));
            ExcelReference[] columnRemainder = columns.Except(ExcelReference.Parse("B:B")).ToArray();

            Assert.Equal(ExcelReferenceKind.WholeColumn, columnOverlap.Kind);
            Assert.Equal("B:C", columnOverlap.ToString());
            Assert.Equal(ExcelReferenceKind.WholeColumn, columnUnion.Kind);
            Assert.Equal("A:D", columnUnion.ToString());
            Assert.Equal(new[] { "A:A", "C:C" }, columnRemainder.Select(item => item.ToString()));
            Assert.All(columnRemainder, item => Assert.Equal(ExcelReferenceKind.WholeColumn, item.Kind));

            ExcelReference rows = ExcelReference.Parse("1:3");
            ExcelReference rowOverlap = rows.Intersect(ExcelReference.Parse("2:4"))!;
            Assert.Equal(ExcelReferenceKind.WholeRow, rowOverlap.Kind);
            Assert.Equal("2:3", rowOverlap.ToString());
        }

        [Fact]
        public void Test_ColumnCellAndMoveMutations_RemapSparklineDestinations() {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet columns = document.AddSheet("Columns");
            columns.AddSparklines("A1:B1", "D1");
            columns.InsertColumnsTransactional(1);
            Assert.Equal("E1", Assert.Single(columns.SdkWorksheetPart().Worksheet
                .Descendants<X14.Sparkline>()).ReferenceSequence!.Text);

            ExcelSheet cells = document.AddSheet("Cells");
            cells.AddSparklines("A1:B1", "D1");
            cells.InsertCells("A1", ExcelCellShiftDirection.Right);
            Assert.Equal("E1", Assert.Single(cells.SdkWorksheetPart().Worksheet
                .Descendants<X14.Sparkline>()).ReferenceSequence!.Text);

            ExcelSheet moved = document.AddSheet("Moved");
            moved.AddSparklines("A1:B1", "D1");
            moved.Range("D1").MoveTo("E1");
            Assert.Equal("E1", Assert.Single(moved.SdkWorksheetPart().Worksheet
                .Descendants<X14.Sparkline>()).ReferenceSequence!.Text);
        }

        [Fact]
        public void Test_ColumnCellAndMoveMutations_RemapQueryTableSortRanges() {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet columns = document.AddSheet("Columns");
            AddRawQueryTableSortState(document, columns, "A1:C10");
            columns.InsertColumnsTransactional(1);
            SortState columnSort = SavedQueryTableSortState(columns);
            Assert.Equal("B1:D10", columnSort.Reference!.Value);
            Assert.Equal("B1:B10", Assert.Single(columnSort.Elements<SortCondition>()).Reference!.Value);

            ExcelSheet cells = document.AddSheet("Cells");
            AddRawQueryTableSortState(document, cells, "A1:C1");
            cells.InsertCells("A1", ExcelCellShiftDirection.Right);
            Assert.Equal("B1:D1", SavedQueryTableSortState(cells).Reference!.Value);

            ExcelSheet moved = document.AddSheet("Moved");
            AddRawQueryTableSortState(document, moved, "A1:C1");
            moved.Range("A1:C1").MoveTo("B2");
            Assert.Equal("B2:D2", SavedQueryTableSortState(moved).Reference!.Value);
        }

        [Fact]
        public void Test_MutationSnapshot_RestoresQueryTableRoots() {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("Data");
            AddRawQueryTableSortState(document, sheet, "A1:C10");
            using var cancellation = new CancellationTokenSource();

            Assert.Throws<OperationCanceledException>(() => sheet.ApplyTransactionalMutation(_ => {
                ExcelPartRef.WorksheetForMetadata(sheet).FirstPartOfKind(ExcelPartKind.QueryTable)
                    .SetRootMarkup(RawQueryTableWithSortState("B2:D11"));
                cancellation.Cancel();
            }, 0, new ExcelMutationPlanOptions(), cancellation.Token));

            Assert.Equal("A1:C10", SavedQueryTableSortState(sheet).Reference!.Value);
        }

        /// <summary>Adds a query table with a refresh sort state over <paramref name="reference"/>, and its connection, through the workbook's own parts.</summary>
        private static void AddRawQueryTableSortState(ExcelDocument document, ExcelSheet sheet, string reference) {
            if (document.WorkbookPartRoot.FirstPartOfKind(ExcelPartKind.Connections).IsNone) {
                var connections = new Connections(new Connection {
                    Id = 1U,
                    Name = "Query",
                    Type = 5U,
                    RefreshedVersion = 7
                });
                document.WorkbookPartRoot.AddNewPart(ExcelPartKind.Connections).Feed(Encoding.UTF8.GetBytes(connections.OuterXml));
            }
            ExcelPartRef.WorksheetForMetadata(sheet).AddNewPart(ExcelPartKind.QueryTable).Feed(RawQueryTableWithSortState(reference));
        }

        private static byte[] RawQueryTableWithSortState(string reference) {
            var sortState = new SortState(
                new SortCondition {
                    Reference = reference.Replace(":C", ":A")
                }) {
                Reference = reference
            };
            var refresh = new QueryTableRefresh(
                new QueryTableFields { Count = 0U },
                sortState) {
                MinimumVersion = (byte)0,
                NextId = 1U
            };
            return Encoding.UTF8.GetBytes(new QueryTable(refresh) {
                Name = "Query",
                ConnectionId = 1U
            }.OuterXml);
        }

        private static SortState SavedQueryTableSortState(ExcelSheet sheet) =>
            Assert.Single(Assert.Single(sheet.SdkWorksheetPart().QueryTableParts).QueryTable!.Descendants<SortState>());
    }
}
