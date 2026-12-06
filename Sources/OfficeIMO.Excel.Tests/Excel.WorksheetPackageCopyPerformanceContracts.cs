using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Fact]
        public void Test_CopyWorksheetFrom_PackageModeRewritesSharedStringsWithoutAdoptingSourceTable() {
            string sourcePath = Path.Combine(_directoryWithFiles, "WorksheetCopyIndexedSource.xlsx");
            string targetPath = Path.Combine(_directoryWithFiles, "WorksheetCopyIndexedTarget.xlsx");

            using (var sourceDocument = ExcelDocument.Create(sourcePath)) {
                ExcelSheet source = sourceDocument.AddSheet("Source");
                source.Cell(1, 1).Value("Region");
                source.Cell(1, 2).Value("Revenue");
                source.Cell(2, 1).Value("NA");
                source.Cell(2, 2).Value(125.5m);
                source.Cell(1, 1).Bold(true);
                source.Cell(1, 2).Bold(true);
                source.AddTable("A1:B2", hasHeader: true, name: "SourceSales", OfficeIMO.Excel.ExcelTableStyle.TableStyleMedium9);
                sourceDocument.Save();
            }

            using (SpreadsheetDocument spreadsheet = SpreadsheetDocument.Open(sourcePath, true)) {
                WorkbookPart workbookPart = spreadsheet.WorkbookPart!;
                Cell textCell = workbookPart.WorksheetParts.Single().Worksheet.Descendants<Cell>()
                    .Single(cell => cell.CellReference?.Value == "A2");
                int sharedIndex = int.Parse(textCell.CellValue!.Text, System.Globalization.CultureInfo.InvariantCulture);
                SharedStringItem item = workbookPart.SharedStringTablePart!.SharedStringTable!.Elements<SharedStringItem>()
                    .ElementAt(sharedIndex);
                item.RemoveAllChildren();
                item.Append(new Run(new RunProperties(new Bold()), new Text("N")), new Run(new Text("A")));
                workbookPart.SharedStringTablePart.SharedStringTable.Save();
            }

            using (var sourceDocument = ExcelDocument.Load(sourcePath, new ExcelLoadOptions { AccessMode = OfficeIMO.DocumentAccessMode.ReadOnly }))
            using (var targetDocument = ExcelDocument.Create(targetPath)) {
                ExcelSheet copied = targetDocument.CopyWorksheetFrom(
                    sourceDocument,
                    "Source",
                    "Imported",
                    ExcelSheetNameValidationMode.Sanitize,
                    new ExcelWorksheetCopyOptions { CopyMode = ExcelWorksheetCopyMode.Package });
                targetDocument.Save();
                targetDocument.AddSheet("AfterCopy").Cell(1, 1).Value("New shared string");
                targetDocument.Save();
            }

            using (SpreadsheetDocument spreadsheet = SpreadsheetDocument.Open(targetPath, false)) {
                WorkbookPart workbookPart = spreadsheet.WorkbookPart!;
                Assert.NotNull(workbookPart.SharedStringTablePart);
                Assert.Equal(
                    new[] { "New shared string" },
                    workbookPart.SharedStringTablePart!.SharedStringTable!.Elements<SharedStringItem>()
                        .Select(static item => item.InnerText));
                WorksheetPart importedPart = workbookPart.WorksheetParts.Single(part =>
                    part.TableDefinitionParts.Any(tablePart => tablePart.Table?.Name?.Value == "SourceSales"));
                Cell header = importedPart.Worksheet.Descendants<Cell>()
                    .Single(cell => cell.CellReference?.Value == "A1");
                Assert.Equal(CellValues.InlineString, header.DataType?.Value);
                Assert.Equal("Region", header.InnerText);
                Assert.NotNull(header.StyleIndex);
                Assert.NotEqual(0U, header.StyleIndex!.Value);
                Cell body = importedPart.Worksheet.Descendants<Cell>().Single(cell => cell.CellReference?.Value == "A2");
                Assert.Equal(CellValues.InlineString, body.DataType?.Value);
                Assert.Equal("NA", body.InnerText);
                Run[] runs = body.InlineString!.Elements<Run>().ToArray();
                Assert.Equal(2, runs.Length);
                Assert.NotNull(runs[0].RunProperties?.GetFirstChild<Bold>());
            }

            using (var targetDocument = ExcelDocument.Load(targetPath, new ExcelLoadOptions { AccessMode = OfficeIMO.DocumentAccessMode.ReadOnly })) {
                using var reader = targetDocument.CreateReader();
                object?[,] values = reader.GetSheet("Imported").ReadRange("A1:B2");
                Assert.Equal("Region", values[0, 0]);
                Assert.Equal("Revenue", values[0, 1]);
                Assert.Equal("NA", values[1, 0]);
                Assert.Equal(125.5d, values[1, 1]);
                Assert.Equal("New shared string", reader.GetSheet("AfterCopy").ReadRange("A1:A1")[0, 0]);
            }

            File.Delete(sourcePath);
            File.Delete(targetPath);
        }

        [Fact]
        public void Test_CopyWorksheetFrom_PackageModeKeepsEveryCellOfAWideMixedRow() {
            // Row 1 interleaves shared strings, numbers, booleans and formulas across many columns. Row 2 has a cell
            // without a reference, so the reader keeps it out of column order with formula cells between its strings.
            const int columns = 300;
            const string spreadsheet = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
            const string relationships = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
            var row1 = new StringBuilder();
            for (int column = 1; column <= columns; column++) {
                string reference = OfficeIMO.Excel.ExcelA1.CellReference(1, column);
                row1.Append((column % 4) switch {
                    0 => $"<c r=\"{reference}\"><f>1+{column}</f></c>",
                    1 => $"<c r=\"{reference}\" t=\"s\"><v>{column % 7}</v></c>",
                    2 => $"<c r=\"{reference}\"><v>{column}</v></c>",
                    _ => $"<c r=\"{reference}\" t=\"b\"><v>{(column % 8 == 3 ? 1 : 0)}</v></c>",
                });
            }
            string row2 = "<c r=\"A2\" t=\"s\"><v>0</v></c><c r=\"B2\"><v>5</v></c><c r=\"C2\" t=\"s\"><v>1</v></c><c r=\"D2\"><f>1+1</f></c>"
                + "<c r=\"E2\" t=\"s\"><v>2</v></c><c t=\"s\"><v>3</v></c><c r=\"G2\" t=\"s\"><v>4</v></c>";
            string sharedItems = string.Concat(Enumerable.Range(0, 7).Select(index => $"<si><t>Text {index}</t></si>"));

            using var sourceStream = new MemoryStream();
            using (var archive = new System.IO.Compression.ZipArchive(sourceStream, System.IO.Compression.ZipArchiveMode.Create, leaveOpen: true)) {
                PackageEntries.Add(archive, "[Content_Types].xml",
                    "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">"
                    + "<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>"
                    + "<Default Extension=\"xml\" ContentType=\"application/xml\"/>"
                    + "<Override PartName=\"/xl/workbook.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml\"/>"
                    + "<Override PartName=\"/xl/worksheets/sheet1.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml\"/>"
                    + "<Override PartName=\"/xl/sharedStrings.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml\"/></Types>");
                PackageEntries.Add(archive, "_rels/.rels",
                    "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">"
                    + $"<Relationship Id=\"rId1\" Type=\"{relationships}/officeDocument\" Target=\"xl/workbook.xml\"/></Relationships>");
                PackageEntries.Add(archive, "xl/workbook.xml",
                    $"<workbook xmlns=\"{spreadsheet}\" xmlns:r=\"{relationships}\"><sheets><sheet name=\"Source\" sheetId=\"1\" r:id=\"rId1\"/></sheets></workbook>");
                PackageEntries.Add(archive, "xl/_rels/workbook.xml.rels",
                    "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">"
                    + $"<Relationship Id=\"rId1\" Type=\"{relationships}/worksheet\" Target=\"worksheets/sheet1.xml\"/>"
                    + $"<Relationship Id=\"rId2\" Type=\"{relationships}/sharedStrings\" Target=\"sharedStrings.xml\"/></Relationships>");
                PackageEntries.Add(archive, "xl/worksheets/sheet1.xml",
                    $"<worksheet xmlns=\"{spreadsheet}\"><sheetData><row r=\"1\">{row1}</row><row r=\"2\">{row2}</row></sheetData></worksheet>");
                PackageEntries.Add(archive, "xl/sharedStrings.xml", $"<sst xmlns=\"{spreadsheet}\" count=\"7\" uniqueCount=\"7\">{sharedItems}</sst>");
            }

            using var targetStream = new MemoryStream();
            using (var sourceDocument = ExcelDocument.Load(new MemoryStream(sourceStream.ToArray()),
                       new ExcelLoadOptions { AccessMode = OfficeIMO.DocumentAccessMode.ReadOnly }))
            using (var targetDocument = ExcelDocument.Create(targetStream)) {
                targetDocument.AddSheet("Existing").Cell(1, 1).Value("Existing");
                targetDocument.CopyWorksheetFrom(sourceDocument, "Source", "Imported", ExcelSheetNameValidationMode.Sanitize,
                    new ExcelWorksheetCopyOptions { CopyMode = ExcelWorksheetCopyMode.Package });
                targetDocument.Save(targetStream);
            }

            using SpreadsheetDocument copy = SpreadsheetDocument.Open(new MemoryStream(targetStream.ToArray()), false);
            WorkbookPart workbookPart = copy.WorkbookPart!;
            string importedId = workbookPart.Workbook!.Sheets!.Elements<Sheet>().Single(sheet => sheet.Name == "Imported").Id!.Value!;
            Row[] rows = ((WorksheetPart)workbookPart.GetPartById(importedId)).Worksheet!.Descendants<Row>().ToArray();
            static string Describe(Cell cell) => cell.CellReference?.Value + " " + cell.DataType?.InnerText + " " + cell.InnerText;

            Assert.Equal(
                Enumerable.Range(1, columns).Select(column => OfficeIMO.Excel.ExcelA1.CellReference(1, column) + ((column % 4) switch {
                    0 => "  1+" + column,
                    1 => " inlineStr Text " + column % 7,
                    2 => "  " + column,
                    _ => " b " + (column % 8 == 3 ? "1" : "0"),
                })),
                rows[0].Elements<Cell>().Select(Describe));
            Assert.Equal(
                new[] { "A2 inlineStr Text 0", "B2  5", "C2 inlineStr Text 1", "D2  1+1", "E2 inlineStr Text 2", " inlineStr Text 3", "G2 inlineStr Text 4" },
                rows[1].Elements<Cell>().Select(Describe));
        }
    }
}
