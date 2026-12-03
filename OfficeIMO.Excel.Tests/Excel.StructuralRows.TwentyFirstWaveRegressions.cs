using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using Xunit;
using Xdr = DocumentFormat.OpenXml.Drawing.Spreadsheet;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Fact]
        public void Test_StructuralRows_HonorsEscapedStructuredReferenceBrackets() {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Cell(1, 1).SetValue("Cost [ old");
            sheet.Cell(2, 1).SetValue(10);
            sheet.Cell(5, 1).SetValue(20);
            sheet.AddTable(
                "A1:A2",
                hasHeader: true,
                name: "Table1",
                OfficeIMO.Excel.ExcelTableStyle.TableStyleMedium2);
            sheet.Cell(1, 3).SetFormula("Table1[Cost '[ old]+Data!A5");

            sheet.InsertRows(5);

            Assert.Equal(
                "Table1[Cost '[ old]+Data!A6",
                sheet.GetFormulaText(1, 3));
        }

        [Fact]
        public void Test_StructuralRows_RemapsQueryTableRefreshSortRanges() {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("Data");
            SortState sortState = AddQueryTableRefreshSortState(
                document,
                sheet,
                "A5:C10");

            sheet.InsertRows(5, 2);

            sortState = QueryTableSortState(sheet);
            Assert.Equal("A7:C12", sortState.Reference!.Value);
            Assert.Equal(
                "A7:A12",
                Assert.Single(sortState.Elements<SortCondition>()).Reference!.Value);

            sheet.DeleteRows(7, 2);

            sortState = QueryTableSortState(sheet);
            Assert.Equal("A7:C10", sortState.Reference!.Value);
            Assert.Equal(
                "A7:A10",
                Assert.Single(sortState.Elements<SortCondition>()).Reference!.Value);
            var validationErrors = document.ValidateOpenXml();
            Assert.True(
                validationErrors.Count == 0,
                string.Join(System.Environment.NewLine, validationErrors));
        }

        [Fact]
        public void Test_StructuralRows_PreflightsQueryTableRefreshSortRanges() {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Cell(1, 1).SetValue("Keep");
            string reference = $"A{ExcelA1.MaxRows}:C{ExcelA1.MaxRows}";
            SortState sortState = AddQueryTableRefreshSortState(
                document,
                sheet,
                reference);

            InvalidOperationException exception = Assert.Throws<InvalidOperationException>(
                () => sheet.InsertRows(1));

            Assert.Contains("row limit", exception.Message);
            Assert.Equal(reference, QueryTableSortState(sheet).Reference!.Value);
            Assert.Equal("Keep", sheet.Cell(1, 1).GetValue<string>());
        }

        [Fact]
        public void Test_StructuralRows_AllowsZeroOffsetDrawingBoundaryAtRowLimit() {
            using var document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = CreateDrawingSheet(document);
            Xdr.TwoCellAnchor anchor = ReplaceWithTwoCellAnchor(
                sheet,
                fromRow: ExcelA1.MaxRows - 2,
                toRow: ExcelA1.MaxRows - 1,
                toRowOffset: "0",
                Xdr.EditAsValues.TwoCell);

            sheet.InsertRows(ExcelA1.MaxRows - 1);

            anchor = SavedTwoCellAnchor(sheet);
            Assert.Equal(
                (ExcelA1.MaxRows - 1).ToString(),
                anchor.FromMarker!.RowId!.Text);
            Assert.Equal(
                ExcelA1.MaxRows.ToString(),
                anchor.ToMarker!.RowId!.Text);
        }

        private static SortState AddQueryTableRefreshSortState(
            ExcelDocument document,
            ExcelSheet sheet,
            string reference) {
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
            OfficeIMO.Excel.OpenXml.ExcelPartRef workbook = OfficeIMO.Excel.OpenXml.ExcelPartRef.Workbook(document);
            OfficeIMO.Excel.OpenXml.ExcelPartRef connectionsPart = workbook.FirstPartOfKind(OfficeIMO.Excel.OpenXml.ExcelPartKind.Connections);
            if (!connectionsPart.Exists) connectionsPart = workbook.AddNewPart(OfficeIMO.Excel.OpenXml.ExcelPartKind.Connections);
            byte[] existing = connectionsPart.ReadAllBytes();
            var connections = existing.Length == 0 ? new Connections() : new Connections(System.Text.Encoding.UTF8.GetString(existing));
            if (!connections
                .Elements<Connection>()
                .Any(connection => connection.Id?.Value == 1U)) {
                connections.Append(
                    new Connection {
                        Id = 1U,
                        Name = "Query",
                        Type = 5U,
                        RefreshedVersion = 7
                    });
            }
            connectionsPart.Feed(System.Text.Encoding.UTF8.GetBytes(connections.OuterXml));
            var queryTable = new QueryTable(refresh) {
                Name = "Query",
                ConnectionId = 1U
            };
            sheet.WorksheetPart.AddNewPart(OfficeIMO.Excel.OpenXml.ExcelPartKind.QueryTable)
                .Feed(System.Text.Encoding.UTF8.GetBytes(queryTable.OuterXml));
            return (SortState)sortState.CloneNode(true);
        }

        /// <summary>The saved refresh sort state of the single query table on <paramref name="sheet"/>.</summary>
        private static SortState QueryTableSortState(ExcelSheet sheet) =>
            Assert.Single(sheet.SdkWorksheetPart().QueryTableParts).QueryTable!.Descendants<SortState>().Single();
    }
}
