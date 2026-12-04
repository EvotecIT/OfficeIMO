using OfficeIMO.Excel;
using OfficeIMO.Excel.GoogleSheets;
using DocumentFormat.OpenXml.Spreadsheet;
using System.Text.Json;
using Xunit;

namespace OfficeIMO.Tests
{
    public partial class Excel
    {
        [Theory]
        [InlineData(false)]
        [InlineData(true)]
        public void Test_GoogleSheetsPivot_ReportsUnsupportedMiddleValuesPlacement(bool valuesOnRows)
        {
            using var created = ExcelDocument.Create();
            var authored = created.AddSheet("Data");
            authored.Cell(1, 1).SetValue("Region");
            authored.Cell(1, 2).SetValue("Product");
            authored.Cell(1, 3).SetValue("Amount");
            authored.Cell(2, 1).SetValue("North");
            authored.Cell(2, 2).SetValue("A");
            authored.Cell(2, 3).SetValue(10d);
            var fields = new[]
            {
                "Region",
                "Product"
            };
            authored.AddPivotTable("A1:C2", "E1", options: new ExcelPivotTableOptions { Name = "Pivot", RowFields = (valuesOnRows ? fields : Array.Empty<string>())is { } authoredRowFields1 ? System.Linq.Enumerable.ToList(authoredRowFields1) : System.Array.Empty<string>(), ColumnFields = (valuesOnRows ? Array.Empty<string>() : fields)is { } authoredColumnFields2 ? System.Linq.Enumerable.ToList(authoredColumnFields2) : System.Array.Empty<string>(), DataFields = new[] { new ExcelPivotDataField("Amount", ExcelPivotDataFunction.Sum, "Revenue"), new ExcelPivotDataField("Amount", ExcelPivotDataFunction.Count, "Entries") }, DataOnRows = valuesOnRows });
            using var document = SdkPackageSnapshot.EditAndLoad(created, package => {
                var definition = package.WorkbookPart!.WorksheetParts.Single().PivotTableParts.Single().PivotTableDefinition!;
                var axis = valuesOnRows ? (DocumentFormat.OpenXml.OpenXmlCompositeElement)definition.RowFields! : definition.ColumnFields!;
                axis.RemoveAllChildren();
                axis.Append(new Field { Index = 0 }, new Field { Index = -2 }, new Field { Index = 1 });
            });
            var sheet = document.Sheets.Single(candidate => candidate.Name == "Data");
            var metadata = Assert.Single(sheet.GetPivotTables());
            Assert.Equal(1, metadata.ValuesAxisPosition);
            Assert.Equal(fields, valuesOnRows ? metadata.RowSourceFields : metadata.ColumnSourceFields);
            var batch = document.BuildGoogleSheetsBatch();
            Assert.Empty(batch.Requests.OfType<GoogleSheetsAddPivotTableRequest>());
            Assert.Single(batch.Report.Notices, n => n.Code == "sheets-pivot-table-unsupported");
        }

        [Theory]
        [InlineData(false, "HORIZONTAL", ExcelPivotTableAxis.AxisColumn)]
        [InlineData(true, "VERTICAL", ExcelPivotTableAxis.AxisRow)]
        public void Test_GoogleSheetsPivot_PreservesMeasureOrientationAndRealValuesNamedField(bool valuesOnRows, string layout, ExcelPivotTableAxis axis)
        {
            using var document = ExcelDocument.Create();
            var sheet = document.AddSheet("Data");
            sheet.Cell(1, 1).SetValue("Values");
            sheet.Cell(1, 2).SetValue("Amount");
            sheet.Cell(2, 1).SetValue("North");
            sheet.Cell(2, 2).SetValue(10d);
            sheet.AddPivotTable("A1:B2", "D1", options: new ExcelPivotTableOptions { Name = "Pivot", RowFields = new[] { "Values" }, DataFields = new[] { new ExcelPivotDataField("Amount", ExcelPivotDataFunction.Sum, "Revenue"), new ExcelPivotDataField("Amount", ExcelPivotDataFunction.Count, "Entries") }, DataOnRows = valuesOnRows });
            var metadata = Assert.Single(sheet.GetPivotTables());
            Assert.Equal(new[] { "Values" }, metadata.RowSourceFields);
            Assert.Empty(metadata.ColumnSourceFields);
            Assert.Equal(axis, metadata.ValuesAxis);
            Assert.Equal(valuesOnRows ? 1 : 0, metadata.ValuesAxisPosition);
            var batch = document.BuildGoogleSheetsBatch();
            var request = Assert.Single(batch.Requests.OfType<GoogleSheetsAddPivotTableRequest>());
            Assert.Equal(0, Assert.Single(request.Rows).SourceColumnOffset);
            Assert.Empty(request.Columns);
            Assert.Equal(layout, request.ValueLayout);
            var payload = GoogleSheetsApiPayloadBuilder.BuildBatchUpdatePayload(batch, GoogleSheetsApiPayloadBuilder.BuildSheetIdMap(batch));
            var pivot = payload.Requests.Where(r => r.UpdateCells != null).SelectMany(r => r.UpdateCells!.Rows).SelectMany(r => r.Values).Select(c => c.PivotTable).Single(p => p != null)!;
            Assert.Equal(layout, pivot.ValueLayout);
            using var json = JsonDocument.Parse(JsonSerializer.Serialize(pivot));
            Assert.Equal(layout, json.RootElement.GetProperty("valueLayout").GetString());
        }

        [Fact]
        public void Test_GoogleSheetsPivot_ReportsUnsupportedOuterValuesPlacement() {
            using var document = ExcelDocument.Load(PivotLayoutOraclePath);
            var batch = document.BuildGoogleSheetsBatch();
            var emitted = batch.Requests.OfType<GoogleSheetsAddPivotTableRequest>().ToArray();
            Assert.Equal(8, emitted.Length);
            Assert.DoesNotContain(emitted, p => p.SheetName.EndsWith("Outer", StringComparison.Ordinal));
            Assert.Equal(4, batch.Report.Notices.Count(n => n.Code == "sheets-pivot-table-unsupported"));
        }
    }
}