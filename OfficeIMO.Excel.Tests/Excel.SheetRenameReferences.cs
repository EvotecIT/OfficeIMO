using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using TableColumn = DocumentFormat.OpenXml.Spreadsheet.TableColumn;
using OfficeFormula = DocumentFormat.OpenXml.Office.Excel.Formula;
using C = DocumentFormat.OpenXml.Drawing.Charts;
using C15 = DocumentFormat.OpenXml.Office2013.Drawing.Chart;
using System.Xml.Linq;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Theory]
        [InlineData(ExcelFileFormat.Xlsx)]
        [InlineData(ExcelFileFormat.Xlsb)]
        public void RenameWorksheetPersistsChartLabelReferenceAndLeavesOpaqueExtensionMarkup(ExcelFileFormat format) {
            var options = new ExcelSaveOptions { Format = format };
            byte[] baseline;
            using (var document = ExcelDocument.Create()) {
                ExcelSheet sheet = document.AddSheet("Data");
                sheet.Cell(1, 1).SetValue("Category");
                sheet.Cell(1, 2).SetValue("Amount");
                sheet.Cell(2, 1).SetValue("Label");
                sheet.Cell(2, 2).SetValue(10);
                sheet.AddChart(OfficeChartType.ColumnClustered, "A1:B2", new ExcelChartOptions { Row = 4, Column = 1 });
                var chart = Assert.Single(sheet.WorksheetPart.DrawingsPart!.ChartParts);
                var group = Assert.Single(chart.ChartSpace.Descendants<C.BarChart>());
                const string labelUri = "{CE6537A1-D6FC-4F65-9D91-7224C49458BB}";
                const string filterUri = "{02D57815-91ED-43CB-92C2-25804820EDAC}";
                var labels = new C.DLblsExtensionList(
                    new C.DLblsExtension(new C15.ChartText(new C.StringReference(new C.Formula("Data!$A$2")))) { Uri = labelUri },
                    new C.DLblsExtension("<c:ext xmlns:c='http://schemas.openxmlformats.org/drawingml/2006/chart' "
                        + "xmlns:v='urn:officeimo:opaque-chart' uri='urn:officeimo:opaque-chart'>"
                        + "<v:reference><c:strRef><c:f>Data!$A$2</c:f></c:strRef>"
                        + "<c:strRef><c:f>Inputs!$A$2</c:f></c:strRef></v:reference></c:ext>"));
                group.AddChild(new C.DataLabels(labels), true);
                Assert.Single(group.Elements<C.BarChartSeries>()).AddChild(new C.BarSerExtensionList(
                    new C.BarSerExtension(new C15.FilteredSeriesTitle(
                        new C15.ChartText(new C.StringReference(new C.Formula("Data!$B$2"))))) { Uri = filterUri }), true);
                baseline = document.ToBytes(options);
            }

            byte[] saved;
            using (var document = ExcelDocument.Load(new MemoryStream(baseline))) {
                document["Data"].Name = "Inputs";
                document["Inputs"].Cell(7, 1).SetValue("Pending");
                saved = document.ToBytes(options);
            }

            using var reopened = ExcelDocument.Load(new MemoryStream(saved));
            Assert.Equal("Pending", reopened["Inputs"].Cell(7, 1).GetValue<string>());
            using var archive = new System.IO.Compression.ZipArchive(new MemoryStream(saved));
            var chartEntry = Assert.Single(archive.Entries, entry => entry.FullName.EndsWith("/charts/chart1.xml", StringComparison.Ordinal));
            using Stream stream = chartEntry.Open();
            XDocument xml = XDocument.Load(stream);
            XNamespace c = "http://schemas.openxmlformats.org/drawingml/2006/chart";
            XNamespace c15 = "http://schemas.microsoft.com/office/drawing/2012/chart";
            Assert.Equal("'Inputs'!$A$2", xml.Descendants(c + "dLbls").Single().Descendants(c15 + "tx")
                .Single().Descendants(c + "f").Single().Value);
            Assert.Equal("'Inputs'!$B$2", xml.Descendants(c15 + "filteredSeriesTitle")
                .Single().Descendants(c + "f").Single().Value);
            Assert.Equal(new[] { "Data!$A$2", "Inputs!$A$2" }, xml.Descendants(XName.Get("reference", "urn:officeimo:opaque-chart"))
                .Single().Descendants(c + "f").Select(formula => formula.Value));
            Assert.Contains(xml.Descendants(c + "ser").SelectMany(series => series.Elements(c + "val")).SelectMany(values => values.Descendants(c + "f")),
                formula => formula.Value.Contains("'Inputs'!", StringComparison.Ordinal));
        }

        [Fact]
        public void Test_RenameWorksheet_UpdatesFormulasDefinedNamesAndInternalHyperlinks() {
            string filePath = Path.Combine(_directoryWithFiles, "RenameWorksheet.References.xlsx");

            try {
                using (var document = ExcelDocument.Create(filePath)) {
                    var data = document.AddSheet("Data", ExcelSheetNameValidationMode.Strict);
                    var summary = document.AddSheet("Summary", ExcelSheetNameValidationMode.Strict);

                    data.Cell(1, 1).SetValue(42);
                    summary.Cell(1, 1).SetFormula("SUM(Data!A1)");
                    summary.SetInternalLink(2, 1, data, "A1", display: "Go");

                    document.SetNamedRange("GlobalData", "'Data'!A1:B2", save: false);
                    data.PageSetup.PrintArea = "A1:B2";
                    data.PageSetup.SetPrintTitles(firstRow: 1, lastRow: 1, firstColumn: 1, lastColumn: 1);

                    data.Name = "Renamed";
                    document.Save(filePath);
                }

                using var spreadsheet = SpreadsheetDocument.Open(filePath, false);
                var workbookPart = spreadsheet.WorkbookPart!;

                var definedNames = workbookPart.Workbook.DefinedNames!.Elements<DefinedName>().ToList();
                Assert.Contains(definedNames, dn => dn.Name == "GlobalData" && dn.Text == "'Renamed'!$A$1:$B$2");
                Assert.Contains(definedNames, dn => dn.Name == "_xlnm.Print_Area" && dn.Text == "'Renamed'!$A$1:$B$2");
                Assert.Contains(definedNames, dn => dn.Name == "_xlnm.Print_Titles" && dn.Text == "'Renamed'!$1:$1,'Renamed'!$A:$A");

                var summarySheet = workbookPart.Workbook.Sheets!.Elements<Sheet>().First(s => s.Name == "Summary");
                var summaryPart = (WorksheetPart)workbookPart.GetPartById(summarySheet.Id!);

                var formulaCell = summaryPart.Worksheet.Descendants<Cell>()
                    .First(c => string.Equals(c.CellReference?.Value, "A1", StringComparison.OrdinalIgnoreCase));
                Assert.Equal("SUM('Renamed'!A1)", formulaCell.CellFormula!.Text);

                var hyperlink = summaryPart.Worksheet.Descendants<Hyperlink>()
                    .First(h => string.Equals(h.Reference?.Value, "A2", StringComparison.OrdinalIgnoreCase));
                Assert.Equal("'Renamed'!A1", hyperlink.Location?.Value);

                using var verify = ExcelDocument.Load(filePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.DocumentAccessMode.ReadOnly });
                Assert.Empty(verify.ValidateOpenXml());
            }
            finally {
                if (File.Exists(filePath)) {
                    File.Delete(filePath);
                }
            }
        }

        [Fact]
        public void Test_RenameWorksheet_UpdatesChartsPivotsAndSparklines() {
            string filePath = Path.Combine(_directoryWithFiles, "RenameWorksheet.ChartPivotSparkline.xlsx");

            try {
                using (var document = ExcelDocument.Create(filePath)) {
                    var data = document.AddSheet("Data", ExcelSheetNameValidationMode.Strict);

                    data.Cell(1, 1).SetValue("Month");
                    data.Cell(1, 2).SetValue("Sales");
                    data.Cell(2, 1).SetValue("Jan");
                    data.Cell(2, 2).SetValue(10);
                    data.Cell(3, 1).SetValue("Feb");
                    data.Cell(3, 2).SetValue(20);

                    data.AddChart(OfficeIMO.OfficeChartType.ColumnClustered, "A1:B3", new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 4, Width = OfficeLength.Pixels(320), Height = OfficeLength.Pixels(220) });
                    data.AddPivotTable("A1:B3", "F1");
                    data.AddSparklines("'Data'!B2:B3", "C2:C3");

                    data.Name = "Renamed Data";
                    document.Save(filePath);
                }

                using var spreadsheet = SpreadsheetDocument.Open(filePath, false);
                var workbookPart = spreadsheet.WorkbookPart!;
                var renamedSheet = workbookPart.Workbook.Sheets!.Elements<Sheet>().First(s => s.Name == "Renamed Data");
                var worksheetPart = (WorksheetPart)workbookPart.GetPartById(renamedSheet.Id!);

                var sparklineFormulas = worksheetPart.Worksheet.Descendants<OfficeFormula>()
                    .Select(f => f.Text)
                    .Where(f => !string.IsNullOrWhiteSpace(f))
                    .ToList();
                Assert.Contains("'Renamed Data'!B2", sparklineFormulas);
                Assert.Contains("'Renamed Data'!B3", sparklineFormulas);
                Assert.DoesNotContain(sparklineFormulas, f => f!.Contains("'Data'!", StringComparison.Ordinal));

                var chartPart = worksheetPart.DrawingsPart!.ChartParts.First();
                var chartFormulas = chartPart.ChartSpace!.Descendants<DocumentFormat.OpenXml.Drawing.Charts.Formula>()
                    .Select(f => f.Text)
                    .Where(f => !string.IsNullOrWhiteSpace(f))
                    .ToList();
                Assert.NotEmpty(chartFormulas);
                Assert.Contains(chartFormulas, f => f!.Contains("'Renamed Data'!", StringComparison.Ordinal));
                Assert.DoesNotContain(chartFormulas, f => f!.Contains("'Data'!", StringComparison.Ordinal));

                var pivotCache = workbookPart.GetPartsOfType<PivotTableCacheDefinitionPart>().Single();
                Assert.Equal("Renamed Data", pivotCache.PivotCacheDefinition!.CacheSource!.WorksheetSource!.Sheet!.Value);

                using var verify = ExcelDocument.Load(filePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.DocumentAccessMode.ReadOnly });
                Assert.Empty(verify.ValidateOpenXml());
            }
            finally {
                if (File.Exists(filePath)) {
                    File.Delete(filePath);
                }
            }
        }

        [Fact]
        public void Test_RenameWorksheet_UpdatesDataValidationAndConditionalFormattingFormulas() {
            string filePath = Path.Combine(_directoryWithFiles, "RenameWorksheet.ValidationAndCf.xlsx");

            try {
                using (var document = ExcelDocument.Create(filePath)) {
                    var data = document.AddSheet("Data", ExcelSheetNameValidationMode.Strict);
                    var summary = document.AddSheet("Summary", ExcelSheetNameValidationMode.Strict);

                    data.Cell(1, 1).SetValue(5);
                    data.Cell(2, 1).SetValue(15);

                    summary.Range("A1:A2").Validation().CustomFormula("COUNTIF(Data!$A$1:$A$2,\">0\")>0");
                    summary.Range("B1:B2").ConditionalFormat().CellIs(ExcelConditionalFormattingOperator.GreaterThan, "Data!$A$1");

                    data.Name = "Renamed Data";
                    document.Save(filePath);
                }

                using var spreadsheet = SpreadsheetDocument.Open(filePath, false);
                var workbookPart = spreadsheet.WorkbookPart!;
                var summarySheet = workbookPart.Workbook.Sheets!.Elements<Sheet>().First(s => s.Name == "Summary");
                var summaryPart = (WorksheetPart)workbookPart.GetPartById(summarySheet.Id!);

                var validation = summaryPart.Worksheet.Descendants<DataValidation>().Single();
                Assert.Equal("COUNTIF('Renamed Data'!$A$1:$A$2,\">0\")>0", validation.GetFirstChild<Formula1>()!.Text);

                var rule = summaryPart.Worksheet.Descendants<ConditionalFormattingRule>().Single();
                Assert.Equal("'Renamed Data'!$A$1", rule.Elements<Formula>().Single().Text);

                using var verify = ExcelDocument.Load(filePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.DocumentAccessMode.ReadOnly });
                Assert.Empty(verify.ValidateOpenXml());
            }
            finally {
                if (File.Exists(filePath)) {
                    File.Delete(filePath);
                }
            }
        }

        [Fact]
        public void Test_RenameWorksheet_RefreshesTocAndBacklinkDisplayText() {
            string filePath = Path.Combine(_directoryWithFiles, "RenameWorksheet.TocAndBacklinks.xlsx");

            try {
                using (var document = ExcelDocument.Create(filePath)) {
                    var data = document.AddSheet("Data", ExcelSheetNameValidationMode.Strict);
                    var summary = document.AddSheet("Summary", ExcelSheetNameValidationMode.Strict);

                    data.Cell(1, 1).SetValue("Value");
                    summary.Cell(1, 1).SetValue("Other");

                    document.AddTableOfContents();
                    document.AddBackLinksToToc();

                    data.Name = "Renamed Data";
                    var toc = document.Sheets.First(s => s.Name == "TOC");
                    toc.Name = "Index";

                    document.Save(filePath);
                }

                using var spreadsheet = SpreadsheetDocument.Open(filePath, false);
                var workbookPart = spreadsheet.WorkbookPart!;

                var indexSheet = workbookPart.Workbook.Sheets!.Elements<Sheet>().First(s => s.Name == "Index");
                var indexPart = (WorksheetPart)workbookPart.GetPartById(indexSheet.Id!);
                var tocLink = indexPart.Worksheet.Descendants<Hyperlink>()
                    .First(h => h.Location?.Value == "'Renamed Data'!A1");
                Assert.Equal("Renamed Data", GetCellText(workbookPart, indexPart, tocLink.Reference!.Value!));

                var renamedSheet = workbookPart.Workbook.Sheets!.Elements<Sheet>().First(s => s.Name == "Renamed Data");
                var renamedPart = (WorksheetPart)workbookPart.GetPartById(renamedSheet.Id!);
                var backlink = renamedPart.Worksheet.Descendants<Hyperlink>()
                    .First(h => string.Equals(h.Reference?.Value, "A2", StringComparison.OrdinalIgnoreCase));
                Assert.Equal("'Index'!A1", backlink.Location?.Value);
                Assert.Equal("← Index", GetCellText(workbookPart, renamedPart, "A2"));

                using var verify = ExcelDocument.Load(filePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.DocumentAccessMode.ReadOnly });
                Assert.Empty(verify.ValidateOpenXml());
            }
            finally {
                if (File.Exists(filePath)) {
                    File.Delete(filePath);
                }
            }
        }

        [Fact]
        public void Test_RenameWorksheet_PreservesExternalWorkbookReferences() {
            string filePath = Path.Combine(_directoryWithFiles, "RenameWorksheet.ExternalReferences.xlsx");

            try {
                using (var document = ExcelDocument.Create(filePath)) {
                    var data = document.AddSheet("Data", ExcelSheetNameValidationMode.Strict);
                    var summary = document.AddSheet("Summary", ExcelSheetNameValidationMode.Strict);

                    data.Cell(1, 1).SetValue(10);
                    summary.Cell(1, 1).SetFormula("SUM(Data!A1,'[Other.xlsx]Data'!A1,[Other.xlsx]Data!A1)");
                    summary.Range("A2:A3").Validation().CustomFormula("COUNTIF(Data!$A$1:$A$3,\">0\")+COUNTIF('[Other.xlsx]Data'!$A$1:$A$3,\">0\")>0");

                    data.Name = "Renamed Data";
                    document.Save(filePath);
                }

                using var spreadsheet = SpreadsheetDocument.Open(filePath, false);
                var workbookPart = spreadsheet.WorkbookPart!;
                var summarySheet = workbookPart.Workbook.Sheets!.Elements<Sheet>().First(s => s.Name == "Summary");
                var summaryPart = (WorksheetPart)workbookPart.GetPartById(summarySheet.Id!);

                var formulaCell = summaryPart.Worksheet.Descendants<Cell>()
                    .First(c => string.Equals(c.CellReference?.Value, "A1", StringComparison.OrdinalIgnoreCase));
                Assert.Equal("SUM('Renamed Data'!A1,'[Other.xlsx]Data'!A1,[Other.xlsx]Data!A1)", formulaCell.CellFormula!.Text);

                var validation = summaryPart.Worksheet.Descendants<DataValidation>().Single();
                Assert.Equal("COUNTIF('Renamed Data'!$A$1:$A$3,\">0\")+COUNTIF('[Other.xlsx]Data'!$A$1:$A$3,\">0\")>0", validation.GetFirstChild<Formula1>()!.Text);

                using var verify = ExcelDocument.Load(filePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.DocumentAccessMode.ReadOnly });
                Assert.Empty(verify.ValidateOpenXml());
            }
            finally {
                if (File.Exists(filePath)) {
                    File.Delete(filePath);
                }
            }
        }

        [Fact]
        public void Test_RenameWorksheet_UpdatesTableDefinitionFormulas() {
            string filePath = Path.Combine(_directoryWithFiles, "RenameWorksheet.TableFormulas.xlsx");

            try {
                using (var document = ExcelDocument.Create(filePath)) {
                    var data = document.AddSheet("Data", ExcelSheetNameValidationMode.Strict);
                    var summary = document.AddSheet("Summary", ExcelSheetNameValidationMode.Strict);

                    data.Cell(1, 1).SetValue(10);
                    data.Cell(2, 1).SetValue(20);

                    summary.Cell(1, 1).SetValue("Label");
                    summary.Cell(1, 2).SetValue("Value");
                    summary.Cell(2, 1).SetValue("A");
                    summary.Cell(2, 2).SetValue(1);
                    summary.Cell(3, 1).SetValue("B");
                    summary.Cell(3, 2).SetValue(2);
                    summary.AddTable("A1:B3", true, "SummaryTable", OfficeIMO.Excel.ExcelTableStyle.TableStyleMedium9);

                    var workbookPart = document._spreadSheetDocument.WorkbookPart!;
                    var summarySheet = workbookPart.Workbook.Sheets!.Elements<Sheet>().First(s => s.Name == "Summary");
                    var summaryPart = (WorksheetPart)workbookPart.GetPartById(summarySheet.Id!);
                    var tablePart = summaryPart.TableDefinitionParts.Single();
                    var valueColumn = tablePart.Table.TableColumns!.Elements<TableColumn>().Last();
                    valueColumn.CalculatedColumnFormula = new CalculatedColumnFormula { Text = "SUM(Data!$A$2,1)" };
                    valueColumn.TotalsRowFormula = new TotalsRowFormula { Text = "SUM(Data!$A$2:$A$3)" };
                    tablePart.Table.TotalsRowShown = true;
                    tablePart.Table.Save();

                    data.Name = "Renamed Data";
                    document.Save(filePath);
                }

                using var spreadsheet = SpreadsheetDocument.Open(filePath, false);
                var workbookPartAfter = spreadsheet.WorkbookPart!;
                var summarySheetAfter = workbookPartAfter.Workbook.Sheets!.Elements<Sheet>().First(s => s.Name == "Summary");
                var summaryPartAfter = (WorksheetPart)workbookPartAfter.GetPartById(summarySheetAfter.Id!);
                var tablePartAfter = summaryPartAfter.TableDefinitionParts.Single();
                var valueColumnAfter = tablePartAfter.Table.TableColumns!.Elements<TableColumn>().Last();

                Assert.Equal("SUM('Renamed Data'!$A$2,1)", valueColumnAfter.CalculatedColumnFormula!.Text);
                Assert.Equal("SUM('Renamed Data'!$A$2:$A$3)", valueColumnAfter.TotalsRowFormula!.Text);

                using var verify = ExcelDocument.Load(filePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.DocumentAccessMode.ReadOnly });
                Assert.Empty(verify.ValidateOpenXml());
            }
            finally {
                if (File.Exists(filePath)) {
                    File.Delete(filePath);
                }
            }
        }
        private static string GetCellText(WorkbookPart workbookPart, WorksheetPart worksheetPart, string cellReference) {
            var cell = worksheetPart.Worksheet.Descendants<Cell>()
                .First(c => string.Equals(c.CellReference?.Value, cellReference, StringComparison.OrdinalIgnoreCase));

            if (cell.DataType?.Value == CellValues.SharedString) {
                int id = int.Parse(cell.CellValue!.InnerText, System.Globalization.CultureInfo.InvariantCulture);
                var item = workbookPart.SharedStringTablePart!.SharedStringTable!.Elements<SharedStringItem>().ElementAt(id);
                if (item.Text != null) {
                    return item.Text.Text ?? string.Empty;
                }

                return string.Concat(item.Descendants<Text>().Select(t => t.Text));
            }

            if (cell.DataType?.Value == CellValues.InlineString) {
                return cell.InlineString?.Text?.Text ?? string.Concat(cell.InlineString?.Descendants<Text>().Select(t => t.Text) ?? Enumerable.Empty<string>());
            }

            return cell.CellValue?.InnerText ?? string.Empty;
        }
    }
}
