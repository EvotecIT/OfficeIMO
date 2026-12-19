using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Drawing;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Fact]
        public void Test_CrossWorkbookCopyDefaultsToValuesAndRemovesActiveFormulas() {
            string sourcePath = Path.Combine(_directoryWithFiles, "SecurityBatch08.FormulaSource.xlsx");
            string targetPath = Path.Combine(_directoryWithFiles, "SecurityBatch08.FormulaTarget.xlsx");

            using (var source = ExcelDocument.Create(sourcePath)) {
                source.AddSheet("Source").Cell(1, 1).Formula("WEBSERVICE(\"https://attacker.invalid/\")");
                source.Save();
            }

            using (SpreadsheetDocument spreadsheet = SpreadsheetDocument.Open(sourcePath, true)) {
                Cell formulaCell = spreadsheet.WorkbookPart!.WorksheetParts.Single().Worksheet.Descendants<Cell>().Single();
                formulaCell.CellValue = new CellValue("7");
                formulaCell.DataType = CellValues.Number;
                spreadsheet.WorkbookPart.WorksheetParts.Single().Worksheet.Save();
            }

            Assert.Equal(ExcelWorksheetCopyMode.Values, new ExcelSheetImportOptions().CopyMode);
            Assert.Equal(ExcelWorksheetCopyMode.Values, new ExcelWorkbookMergeOptions().CopyMode);

            using (var source = ExcelDocument.Load(sourcePath, new ExcelLoadOptions { AccessMode = OfficeDocumentAccessMode.ReadOnly }))
            using (var target = ExcelDocument.Create(targetPath)) {
                target.ImportSheet(source.GetSheet("Source"), "Imported");
                target.Save();
            }

            using (SpreadsheetDocument spreadsheet = SpreadsheetDocument.Open(targetPath, false)) {
                Cell copiedCell = GetWorksheetPartByNameForOperations(spreadsheet, "Imported").Worksheet.Descendants<Cell>().Single();
                Assert.Null(copiedCell.CellFormula);
                Assert.Equal("7", copiedCell.CellValue?.Text);
            }
        }

        [Fact]
        public void Test_ValuesWorksheetCopyRemovesActiveTableFormulas() {
            string sourcePath = Path.Combine(_directoryWithFiles, "SecurityBatch08.TableFormulaSource.xlsx");
            string targetPath = Path.Combine(_directoryWithFiles, "SecurityBatch08.TableFormulaTarget.xlsx");

            using (var source = ExcelDocument.Create(sourcePath)) {
                ExcelSheet sheet = source.AddSheet("Source");
                sheet.Cell(1, 1).Value("Name");
                sheet.Cell(1, 2).Value("Result");
                sheet.Cell(2, 1).Value("Ada");
                sheet.Cell(2, 2).Value(7);
                sheet.AddTable("A1:B2", hasHeaderRow: true, name: "CalculatedResults", OfficeIMO.Excel.ExcelTableStyle.TableStyleMedium2);
                source.Save();
            }

            AddTableCalculatedColumnFormula(sourcePath, "Source", "Result", "WEBSERVICE(\"https://attacker.invalid/\")");

            using (var source = ExcelDocument.Load(sourcePath, new ExcelLoadOptions { AccessMode = OfficeDocumentAccessMode.ReadOnly }))
            using (var target = ExcelDocument.Create(targetPath)) {
                target.ImportSheet(source.GetSheet("Source"), "Imported");
                target.Save();
            }

            using SpreadsheetDocument spreadsheet = SpreadsheetDocument.Open(targetPath, false);
            WorksheetPart copiedPart = GetWorksheetPartByNameForOperations(spreadsheet, "Imported");
            Table copiedTable = Assert.Single(copiedPart.TableDefinitionParts).Table!;
            Assert.DoesNotContain(copiedTable.Descendants<OpenXmlElement>(), element =>
                string.Equals(element.LocalName, "calculatedColumnFormula", StringComparison.Ordinal) ||
                string.Equals(element.LocalName, "totalsRowFormula", StringComparison.Ordinal));
            Cell cachedValue = copiedPart.Worksheet.Descendants<Cell>().Single(cell => cell.CellReference?.Value == "B2");
            Assert.Null(cachedValue.CellFormula);
            Assert.Equal("7", cachedValue.CellValue?.Text);
        }

        [Fact]
        public void Test_PackageWorksheetCopyRejectsExternalWorkbookReferencesWithoutOptIn() {
            string sourcePath = Path.Combine(_directoryWithFiles, "SecurityBatch08.ExternalSource.xlsx");
            string targetPath = Path.Combine(_directoryWithFiles, "SecurityBatch08.ExternalTarget.xlsx");

            using (var source = ExcelDocument.Create(sourcePath)) {
                source.AddSheet("External").Cell(1, 1).Formula("[1]Sheet1!A1");
                source.Save();
            }

            AddExternalWorkbookReference(sourcePath);
            using var sourceDocument = ExcelDocument.Load(sourcePath, new ExcelLoadOptions { AccessMode = OfficeDocumentAccessMode.ReadOnly });
            using var targetDocument = ExcelDocument.Create(targetPath);

            InvalidOperationException exception = Assert.Throws<InvalidOperationException>(() =>
                targetDocument.ImportSheet(sourceDocument.GetSheet("External"), "Imported", ExcelSheetNameValidationMode.Sanitize, new ExcelSheetImportOptions {
                    CopyMode = ExcelWorksheetCopyMode.Package
                }));
            Assert.Contains("CopyExternalWorkbookReferences", exception.Message, StringComparison.Ordinal);
        }

        [Fact]
        public void Test_PackageWorksheetCopyBoundsTransitiveDefinedNames() {
            string sourcePath = Path.Combine(_directoryWithFiles, "SecurityBatch08.NamesSource.xlsx");
            string targetPath = Path.Combine(_directoryWithFiles, "SecurityBatch08.NamesTarget.xlsx");

            using (var source = ExcelDocument.Create(sourcePath)) {
                source.AddSheet("Names").Cell(1, 1).Formula("NameOne");
                source.Save();
            }

            AddDefinedName(sourcePath, "NameOne", "NameTwo+1");
            AddDefinedName(sourcePath, "NameTwo", "NameThree+1");
            AddDefinedName(sourcePath, "NameThree", "1");

            using var sourceDocument = ExcelDocument.Load(sourcePath, new ExcelLoadOptions { AccessMode = OfficeDocumentAccessMode.ReadOnly });
            using var targetDocument = ExcelDocument.Create(targetPath);
            int originalSheetCount = targetDocument.Sheets.Count;
            OfficeIMO.OfficeLimitExceededException exception = Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() =>
                targetDocument.ImportSheet(sourceDocument.GetSheet("Names"), "Imported", ExcelSheetNameValidationMode.Sanitize, new ExcelSheetImportOptions {
                    CopyMode = ExcelWorksheetCopyMode.Package,
                    MaxDefinedNames = 2
                }));
            Assert.Contains("defined-name limit", exception.Message, StringComparison.Ordinal);
            Assert.Equal(originalSheetCount, targetDocument.Sheets.Count);
        }

        [Fact]
        public void Test_PackageWorkbookMergeSharesDefinedNameBudgetAcrossSheets() {
            string sourcePath = Path.Combine(_directoryWithFiles, "SecurityBatch08.MergeNamesSource.xlsx");
            string targetPath = Path.Combine(_directoryWithFiles, "SecurityBatch08.MergeNamesTarget.xlsx");

            using (var source = ExcelDocument.Create(sourcePath)) {
                source.AddSheet("First").Cell(1, 1).Formula("FirstName");
                source.AddSheet("Second").Cell(1, 1).Formula("ThirdName");
                source.Save();
            }

            AddDefinedName(sourcePath, "FirstName", "SecondName+1");
            AddDefinedName(sourcePath, "SecondName", "1");
            AddDefinedName(sourcePath, "ThirdName", "FourthName+1");
            AddDefinedName(sourcePath, "FourthName", "1");

            using var sourceDocument = ExcelDocument.Load(sourcePath, new ExcelLoadOptions { AccessMode = OfficeDocumentAccessMode.ReadOnly });
            using var targetDocument = ExcelDocument.Create(targetPath);
            int originalSheetCount = targetDocument.Sheets.Count;
            OfficeIMO.OfficeLimitExceededException exception = Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() =>
                targetDocument.MergeWorkbookFrom(sourceDocument, new ExcelWorkbookMergeOptions {
                    CopyMode = ExcelWorksheetCopyMode.Package,
                    MaxDefinedNames = 3
                }));
            Assert.Contains("defined-name limit", exception.Message, StringComparison.Ordinal);
            Assert.Equal(originalSheetCount, targetDocument.Sheets.Count);
        }

        [Fact]
        public void Test_PackageWorkbookMergeDoesNotCopyUnrelatedLocalDefinedNames() {
            string sourcePath = Path.Combine(_directoryWithFiles, "SecurityBatch08.LocalNamesSource.xlsx");
            string targetPath = Path.Combine(_directoryWithFiles, "SecurityBatch08.LocalNamesTarget.xlsx");

            using (var source = ExcelDocument.Create(sourcePath)) {
                source.AddSheet("First").Cell(1, 1).Formula("Rate");
                source.AddSheet("Second").Cell(1, 1).Value(2);
                source.Save();
            }

            AddDefinedName(sourcePath, "Rate", "1");
            AddDefinedName(sourcePath, "Rate", "2", localSheetId: 1U);

            using var sourceDocument = ExcelDocument.Load(sourcePath, new ExcelLoadOptions { AccessMode = OfficeDocumentAccessMode.ReadOnly });
            using var targetDocument = ExcelDocument.Create(targetPath);
            ExcelWorkbookMergeResult result = targetDocument.MergeWorkbookFrom(sourceDocument, new ExcelWorkbookMergeOptions {
                CopyMode = ExcelWorksheetCopyMode.Package,
                MaxDefinedNames = 1
            });

            Assert.Equal(2, result.SheetCount);
            Assert.Single(targetDocument.SdkWorkbookPart().Workbook.DefinedNames!.Elements<DefinedName>());
        }

        [Fact]
        public void Test_PackageWorkbookMergeCopiesExplicitlyQualifiedLocalDefinedName() {
            string sourcePath = Path.Combine(_directoryWithFiles, "SecurityBatch08.QualifiedLocalNameSource.xlsx");
            string targetPath = Path.Combine(_directoryWithFiles, "SecurityBatch08.QualifiedLocalNameTarget.xlsx");

            using (var source = ExcelDocument.Create(sourcePath)) {
                source.AddSheet("First").Cell(1, 1).Formula("Second!Rate");
                source.AddSheet("Second").Cell(1, 1).Value(2);
                source.Save();
            }

            AddDefinedName(sourcePath, "Rate", "1");
            AddDefinedName(sourcePath, "Rate", "2", localSheetId: 1U);

            using var sourceDocument = ExcelDocument.Load(sourcePath, new ExcelLoadOptions { AccessMode = OfficeDocumentAccessMode.ReadOnly });
            using var targetDocument = ExcelDocument.Create(targetPath);
            targetDocument.MergeWorkbookFrom(sourceDocument, new ExcelWorkbookMergeOptions {
                CopyMode = ExcelWorksheetCopyMode.Package,
                MaxDefinedNames = 1
            });

            DefinedName copied = Assert.Single(targetDocument.SdkWorkbookPart().Workbook.DefinedNames!.Elements<DefinedName>());
            Assert.Equal("Rate", copied.Name?.Value);
            Assert.Equal(1U, copied.LocalSheetId?.Value);
        }

        [Theory]
        [InlineData("row-index")]
        [InlineData("row-style")]
        [InlineData("column-index")]
        [InlineData("column-style")]
        [InlineData("cell-style")]
        public void Test_PackageWorksheetCopyIgnoresMalformedStyledRows(string malformedKind) {
            string sourcePath = Path.Combine(_directoryWithFiles, "SecurityBatch08.MalformedRowSource.xlsx");
            string targetPath = Path.Combine(_directoryWithFiles, "SecurityBatch08.MalformedRowTarget.xlsx");

            using (var source = ExcelDocument.Create(sourcePath)) {
                ExcelSheet sheet = source.AddSheet("Rows");
                sheet.Cell(1, 1).Value("safe");
                sheet.Cell(1, 1).Bold(true);
                source.Save();
            }

            using (SpreadsheetDocument spreadsheet = SpreadsheetDocument.Open(sourcePath, true)) {
                Worksheet worksheet = spreadsheet.WorkbookPart!.WorksheetParts.Single().Worksheet;
                if (malformedKind.StartsWith("row", StringComparison.Ordinal)) {
                    Row malformed = new Row();
                    malformed.SetAttribute(new OpenXmlAttribute(string.Empty, "r", string.Empty,
                        malformedKind == "row-index" ? "not-a-row" : "2"));
                    malformed.SetAttribute(new OpenXmlAttribute(string.Empty, "s", string.Empty, "not-a-style"));
                    worksheet.GetFirstChild<SheetData>()!.Append(malformed);
                } else if (malformedKind.StartsWith("column", StringComparison.Ordinal)) {
                    var malformed = new Column { Min = 2U, Max = 2U, Style = 0U };
                    malformed.SetAttribute(new OpenXmlAttribute(string.Empty,
                        malformedKind == "column-index" ? "min" : "style", string.Empty, "invalid"));
                    worksheet.InsertBefore(new Columns(malformed), worksheet.GetFirstChild<SheetData>()!);
                } else {
                    var malformed = new Cell { CellReference = "B2", CellValue = new CellValue("2") };
                    malformed.SetAttribute(new OpenXmlAttribute(string.Empty, "s", string.Empty, "not-a-style"));
                    worksheet.GetFirstChild<SheetData>()!.Append(new Row(malformed) { RowIndex = 2U });
                }
                worksheet.Save();
            }

            using var sourceDocument = ExcelDocument.Load(sourcePath, new ExcelLoadOptions { AccessMode = OfficeDocumentAccessMode.ReadOnly });
            using var targetDocument = ExcelDocument.Create(targetPath);
            ExcelSheet copied = targetDocument.ImportSheet(sourceDocument.GetSheet("Rows"), "Imported", ExcelSheetNameValidationMode.Sanitize, new ExcelSheetImportOptions {
                CopyMode = ExcelWorksheetCopyMode.Package
            });
            Assert.Equal("Imported", copied.Name);
            Assert.Equal("safe", copied.Cell(1, 1).GetValue<string>());
            Assert.True(copied.Cell(1, 1).GetStyle().Bold);
        }

        [Fact]
        public void Test_MalformedTimePeriodTokenDoesNotCrashRuleProjection() {
            using var stream = new MemoryStream();
            using ExcelDocument created = ExcelDocument.Create(stream);
            ExcelSheet createdSheet = created.AddSheet("Rules");
            createdSheet.Cell(1, 1).Value(DateTime.Today);
            createdSheet.Range("A1").ConditionalFormat().TimePeriod(ExcelConditionalTimePeriod.Today, fillColor: global::OfficeIMO.OfficeColor.Parse("C6EFCE"));

            using ExcelDocument document = SdkPackageSnapshot.EditAndLoad(created, package => {
                ConditionalFormattingRule rule = package.WorkbookPart!.WorksheetParts.Single().Worksheet
                    .Descendants<ConditionalFormattingRule>()
                    .Single(item => item.Type?.Value == ConditionalFormatValues.TimePeriod);
                rule.SetAttribute(new OpenXmlAttribute(string.Empty, "timePeriod", string.Empty, "attacker-token"));
            });
            ExcelSheet sheet = document["Rules"];

            ExcelConditionalFormat projected = Assert.Single(sheet.GetConditionalFormattingRules("A1"));
            Assert.Null(projected.TimePeriod);
        }

        [Fact]
        public void Test_PageBreakImageExportRejectsAggregateResultAmplification() {
            using var stream = new MemoryStream();
            using ExcelDocument document = ExcelDocument.Create(stream);
            ExcelSheet sheet = document.AddSheet("Pages");
            for (int row = 1; row <= 4; row++) {
                for (int column = 1; column <= 4; column++) {
                    sheet.Cell(row, column).Value(row * column);
                }
            }

            sheet.AddManualRowPageBreak(2, save: false);
            sheet.AddManualColumnPageBreak(2, save: false);
            OfficeIMO.OfficeLimitExceededException exception = Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() =>
                sheet.ToImages(new ExcelImageExportOptions {
                    Format = OfficeImageExportFormat.Svg,
                    Scope = ExcelImageExportScope.Range, Range = "A1:D4",
                    PageBreaks = ExcelImageExportPageBreaks.Manual,
                    MaxPageBreakImages = 3
                }));
            Assert.Contains("configured aggregate result limit", exception.Message, StringComparison.Ordinal);
        }

        [Fact]
        public void Test_PageBreakImageExportBoundsMalformedRecordInspection() {
            using var stream = new MemoryStream();
            using ExcelDocument created = ExcelDocument.Create(stream);
            created.AddSheet("Pages").Cell(1, 1).Value("safe");
            var rowBreaks = new RowBreaks();
            for (uint index = 0; index < 65U; index++) {
                rowBreaks.Append(new Break {
                    Id = 10_000U + index,
                    ManualPageBreak = true
                });
            }

            using ExcelDocument document = SdkPackageSnapshot.EditAndLoad(created, package =>
                package.WorkbookPart!.WorksheetParts.Single().Worksheet.Append(rowBreaks));
            ExcelSheet sheet = document["Pages"];
            OfficeIMO.OfficeLimitExceededException exception = Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() =>
                sheet.ToImages(new ExcelImageExportOptions {
                    Format = OfficeImageExportFormat.Svg,
                    Scope = ExcelImageExportScope.Range, Range = "A1:A1",
                    PageBreaks = ExcelImageExportPageBreaks.Manual,
                    MaxPageBreakImages = 1
                }));
            Assert.Contains("inspection budget", exception.Message, StringComparison.Ordinal);
        }

        [Fact]
        public void Test_NumberFormatPrecisionIsBoundedBeforeAllocation() {
            Assert.Equal(30, ExcelNumberFormats.MaxDecimalPlaces);
            Assert.Throws<ArgumentOutOfRangeException>(() => ExcelNumberFormats.Get(ExcelNumberPreset.Decimal, 31));
            Assert.Throws<ArgumentOutOfRangeException>(() => new ExcelColumnFormatPlan().Add("Value", ExcelNumberPreset.Decimal, decimals: 31));
        }
    }
}
