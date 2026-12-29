using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using Xunit;
using X14 = DocumentFormat.OpenXml.Office2010.Excel;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Fact]
        public void Test_MutationSnapshot_RestoresDeletedCommentPartRelationships() {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.AddComment("A1", "Legacy", "Tester");
            ExcelThreadedCommentResult threaded = sheet.AddThreadedComment("B1", "Threaded", "Tester");
            var worksheetPart = sheet.WorksheetPart;
            var legacyPart = worksheetPart.FirstPartOfKind(OfficeIMO.Excel.OpenXml.ExcelPartKind.WorksheetComments);
            Assert.True(legacyPart.Exists);
            var threadedPart = Assert.Single(worksheetPart.PartsOfKind(OfficeIMO.Excel.OpenXml.ExcelPartKind.ThreadedComments));
            var vmlPart = Assert.Single(worksheetPart.PartsOfKind(OfficeIMO.Excel.OpenXml.ExcelPartKind.VmlDrawing));
            string? legacyRelationshipId = worksheetPart.GetIdOfPart(legacyPart);
            string? threadedRelationshipId = worksheetPart.GetIdOfPart(threadedPart);
            string? vmlRelationshipId = worksheetPart.GetIdOfPart(vmlPart);
            using var cancellation = new CancellationTokenSource();

            Assert.Throws<OperationCanceledException>(() => sheet.ApplyTransactionalMutation(_ => {
                sheet.ClearComment("A1");
                Assert.True(sheet.RemoveThreadedComment(threaded.Id));
                Assert.False(sheet.WorksheetPart.FirstPartOfKind(OfficeIMO.Excel.OpenXml.ExcelPartKind.WorksheetComments).Exists);
                Assert.Empty(sheet.WorksheetPart.PartsOfKind(OfficeIMO.Excel.OpenXml.ExcelPartKind.ThreadedComments));
                Assert.Empty(sheet.WorksheetPart.PartsOfKind(OfficeIMO.Excel.OpenXml.ExcelPartKind.VmlDrawing));
                cancellation.Cancel();
            }, 0, new ExcelMutationPlanOptions(), cancellation.Token));

            Assert.NotNull(legacyRelationshipId);
            WorksheetPart saved = sheet.SdkWorksheetPart();
            Assert.Equal(legacyRelationshipId, saved.GetIdOfPart(saved.WorksheetCommentsPart!));
            Assert.Equal(threadedRelationshipId, saved.GetIdOfPart(Assert.Single(saved.WorksheetThreadedCommentsParts)));
            Assert.Equal(vmlRelationshipId, saved.GetIdOfPart(Assert.Single(saved.VmlDrawingParts)));
            Assert.Equal("Legacy", Assert.Single(sheet.GetComments(), note => note.CellReference == "A1").Text);
            Assert.Equal("Threaded", Assert.Single(sheet.GetThreadedComments()).Text);
            Assert.Empty(document.ValidateDocument());
        }

        [Fact]
        public void Test_AutoFilterCriteria_RejectQualifiedRangesWithoutReplacingLocalState() {
            using var document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Data");
            document.AddSheet("Other");
            sheet.Range("A1:C3").AutoFilter().Column(1).Blanks();

            Assert.Throws<ArgumentException>(() => sheet.Range("Other!A1:C3").AutoFilter().Column(1).Blanks());
            Assert.Throws<ArgumentException>(() => sheet.Range("Data!A1:C3").AutoFilter().Column(2).TopBottom(5));

            ExcelAutoFilterInfo filter = Assert.Single(sheet.GetAutoFilters());
            Assert.Equal("A1:C3", filter.Range);
            Assert.Equal(1U, Assert.Single(filter.Columns).ColumnOffset);
        }

        [Fact]
        public void Test_TableResize_RejectsMergedCellIntersectionBeforeMutation() {
            using var document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Cell(1, 1).Value("A");
            sheet.Cell(2, 1).Value(1);
            sheet.Cell(3, 1).Value(2);
            sheet.AddTable("A1:A3", true, "Sales", OfficeIMO.Excel.ExcelTableStyle.TableStyleMedium2);
            sheet.Range("B2:C2").Merge();

            Assert.Throws<InvalidOperationException>(() =>
                sheet.ResizeTable("Sales", "A1:C3"));

            Assert.Equal("A1:A3", Assert.Single(document.GetTables()).Range);
        }

        [Fact]
        public void Test_StructuralColumns_RejectsEmptyBoundaryColumnDefinition() {
            using var created = ExcelDocument.Create();
            created.AddSheet("Data");
            using ExcelDocument document = SdkMarkupEdits.EditWorksheetAndLoad(created, "Data", worksheet => {
                var columns = new Columns(new Column {
                    Min = (uint)ExcelA1.MaxColumns,
                    Max = (uint)ExcelA1.MaxColumns,
                    Width = 12D,
                    CustomWidth = true,
                });
                worksheet.InsertBefore(columns, worksheet.GetFirstChild<SheetData>());
            });
            ExcelSheet sheet = document.GetSheet("Data");

            Assert.Throws<InvalidOperationException>(() => sheet.PlanInsertColumns(1));

            Column column = Assert.Single(sheet.SdkWorksheetPart().Worksheet.Descendants<Column>());
            Assert.Equal((uint)ExcelA1.MaxColumns, column.Max!.Value);
        }

        [Fact]
        public void Test_SparklineType_LineDefaultDoesNotSplitImportedGroup() {
            using var created = ExcelDocument.Create();
            created.AddSheet("Data").AddSparklines("A1:C2", "D1:D2");
            using ExcelDocument document = SdkMarkupEdits.EditWorksheetAndLoad(created, "Data",
                worksheet => Assert.Single(worksheet.Descendants<X14.SparklineGroup>()).Type = null);
            ExcelSheet sheet = document.GetSheet("Data");

            Assert.Equal(0, sheet.SetSparklineType("D1", ExcelSparklineType.Line));
            Assert.Single(sheet.SdkWorksheetPart().Worksheet.Descendants<X14.SparklineGroup>());
            Assert.Equal(2, sheet.GetSparklines().Count);
        }

        [Fact]
        public void Test_StructuralColumns_RemapsWorksheetFilterCriteria() {
            using var document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Range("A1:C3").AutoFilter().Column(1).Blanks();
            sheet.Range("A1:C3").AutoFilter().Column(2).TopBottom(5);

            sheet.InsertColumnsTransactional(2);

            ExcelAutoFilterInfo inserted = Assert.Single(sheet.GetAutoFilters());
            Assert.Equal("A1:D3", inserted.Range);
            Assert.Equal(new uint[] { 2U, 3U }, inserted.Columns.Select(column => column.ColumnOffset).OrderBy(value => value));

            sheet.DeleteColumnsTransactional(3);

            ExcelAutoFilterInfo deleted = Assert.Single(sheet.GetAutoFilters());
            Assert.Equal("A1:C3", deleted.Range);
            Assert.Equal(new uint[] { 2U }, deleted.Columns.Select(column => column.ColumnOffset));
        }

        [Fact]
        public void Test_StructuralColumns_RemapsManualColumnPageBreaks() {
            using var document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.AddManualColumnPageBreak(2);
            sheet.AddManualColumnPageBreak(4);

            sheet.InsertColumnsTransactional(2);
            Assert.Equal(new[] { 3, 5 }, sheet.GetManualColumnPageBreaks());

            sheet.DeleteColumnsTransactional(3);
            Assert.Equal(new[] { 4 }, sheet.GetManualColumnPageBreaks());
            ColumnBreaks columnBreaks = sheet.SdkWorksheetPart().Worksheet.GetFirstChild<ColumnBreaks>()!;
            Assert.Equal(1U, columnBreaks.Count!.Value);
            Assert.Equal(1U, columnBreaks.ManualBreakCount!.Value);
        }
    }
}
