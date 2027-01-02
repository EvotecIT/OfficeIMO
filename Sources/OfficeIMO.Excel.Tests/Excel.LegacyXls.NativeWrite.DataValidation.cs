using OpenXmlDataValidationOperatorValues = DocumentFormat.OpenXml.Spreadsheet.DataValidationOperatorValues;
using OpenXmlDataValidationValues = DocumentFormat.OpenXml.Spreadsheet.DataValidationValues;
using OpenXmlFormula1 = DocumentFormat.OpenXml.Spreadsheet.Formula1;
using OfficeIMO.Excel;
using OfficeIMO.Excel.LegacyXls;
using OfficeIMO.Excel.LegacyXls.Model;
using System.Globalization;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Fact]
        public void LegacyXls_NativeSave_WritesAdditionalWorksheetDataValidationTypes() {
            string openXmlPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xlsx");
            string xlsOutputPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xls");
            DateTime minimumDate = new DateTime(2024, 1, 1);
            DateTime maximumDate = new DateTime(2024, 12, 31);

            try {
                using (ExcelDocument document = ExcelDocument.Create(openXmlPath)) {
                    ExcelSheet sheet = document.AddSheet("MoreValidation");
                    sheet.Cell(1, 1).Value("Amount");
                    sheet.Cell(1, 2).Value("Date");
                    sheet.Cell(1, 3).Value("Code");
                    sheet.Cell(2, 1).Value(5d);

                    sheet.Range("B2:B5").Validation().Date(ExcelDataValidationOperator.Between, minimumDate, maximumDate, errorTitle: "Invalid date", errorMessage: "Use a date in 2024.");
                    sheet.Range("C2:C5").Validation().TextLength(ExcelDataValidationOperator.LessThanOrEqual, 12, errorTitle: "Invalid code", errorMessage: "Use at most 12 characters.");
                    sheet.Range("A2:A5").Validation().CustomFormula("A2>0", errorTitle: "Invalid amount", errorMessage: "Use a positive amount.");

                    document.Save(xlsOutputPath);
                }

                using LegacyXlsLoadResult result = ExcelDocument.LoadLegacyXlsWithReport(xlsOutputPath);
                Assert.False(result.HasImportErrors);
                Assert.False(result.HasUnsupportedFeatures);

                LegacyXlsWorksheet legacySheet = Assert.Single(result.Workbook.Worksheets);
                LegacyXlsDataValidationCollectionRecord collection = Assert.Single(legacySheet.DataValidationCollections);
                Assert.Equal(3U, collection.DeclaredValidationCount);
                Assert.Equal(3, legacySheet.DataValidations.Count);

                string expectedMinimumDate = minimumDate.ToOADate().ToString(CultureInfo.InvariantCulture);
                string expectedMaximumDate = maximumDate.ToOADate().ToString(CultureInfo.InvariantCulture);
                LegacyXlsDataValidation dateValidation = Assert.Single(legacySheet.DataValidations, validation => validation.Type == LegacyXlsDataValidationType.Date);
                Assert.Equal(LegacyXlsDataValidationOperator.Between, dateValidation.Operator);
                Assert.Equal(expectedMinimumDate, dateValidation.Formula1);
                Assert.Equal(expectedMaximumDate, dateValidation.Formula2);
                Assert.Equal("B2:B5", Assert.Single(dateValidation.Ranges));

                LegacyXlsDataValidation textLengthValidation = Assert.Single(legacySheet.DataValidations, validation => validation.Type == LegacyXlsDataValidationType.TextLength);
                Assert.Equal(LegacyXlsDataValidationOperator.LessThanOrEqual, textLengthValidation.Operator);
                Assert.Equal("12", textLengthValidation.Formula1);
                Assert.Equal("C2:C5", Assert.Single(textLengthValidation.Ranges));

                LegacyXlsDataValidation customValidation = Assert.Single(legacySheet.DataValidations, validation => validation.Type == LegacyXlsDataValidationType.Custom);
                Assert.Equal("A2>0", customValidation.Formula1);
                Assert.Equal("A2:A5", Assert.Single(customValidation.Ranges));

                ExcelSheet projectedSheet = result.Document.Sheets[0];
                ExcelDataValidation projectedDate = Assert.Single(projectedSheet.GetDataValidations("B2:B5"));
                Assert.Equal(ExcelDataValidationType.Date, projectedDate.Type);
                Assert.Equal(ExcelDataValidationOperator.Between, projectedDate.Operator);
                Assert.Equal(expectedMinimumDate, projectedDate.Formula1);
                Assert.Equal(expectedMaximumDate, projectedDate.Formula2);

                ExcelDataValidation projectedTextLength = Assert.Single(projectedSheet.GetDataValidations("C2:C5"));
                Assert.Equal(ExcelDataValidationType.TextLength, projectedTextLength.Type);
                Assert.Equal(ExcelDataValidationOperator.LessThanOrEqual, projectedTextLength.Operator);
                Assert.Equal("12", projectedTextLength.Formula1);

                ExcelDataValidation projectedCustom = Assert.Single(projectedSheet.GetDataValidations("A2:A5"));
                Assert.Equal(ExcelDataValidationType.Custom, projectedCustom.Type);
                Assert.Equal("A2>0", projectedCustom.Formula1);
            } finally {
                TryDelete(openXmlPath);
                TryDelete(xlsOutputPath);
            }
        }

        [Fact]
        public void LegacyXls_NativeSave_WritesRangeAndNamedListDataValidations() {
            string openXmlPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xlsx");
            string xlsOutputPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xls");

            try {
                using (ExcelDocument document = ExcelDocument.Create(openXmlPath)) {
                    ExcelSheet options = document.AddSheet("Options");
                    ExcelSheet input = document.AddSheet("Input");

                    options.Cell(1, 1).Value("Open");
                    options.Cell(2, 1).Value("Closed");
                    options.Cell(3, 1).Value("Pending");
                    options.Range("B1:B3").Validation().ListRange("A1:A3");

                    document.SetNamedRange("StatusOptions", "'Options'!A1:A3", save: false);
                    input.Range("B2:B5").Validation().ListRange("$A$1:$A$3", "Options");
                    input.Range("C2:C5").Validation().ListNamedRange("StatusOptions");

                    document.Save(xlsOutputPath);
                }

                using LegacyXlsLoadResult result = ExcelDocument.LoadLegacyXlsWithReport(xlsOutputPath);
                result.EnsureNoImportErrors();
                Assert.False(result.HasUnsupportedFeatures, FormatUnsupportedFeatures(result.UnsupportedFeatures));

                LegacyXlsWorksheet optionsSheet = result.Workbook.Worksheets[0];
                LegacyXlsWorksheet inputSheet = result.Workbook.Worksheets[1];

                LegacyXlsDataValidation sameSheetRange = Assert.Single(optionsSheet.DataValidations);
                Assert.Equal(LegacyXlsDataValidationType.List, sameSheetRange.Type);
                Assert.Equal(LegacyXlsDataValidationListSourceKind.Range, sameSheetRange.ListSourceKind);
                Assert.Equal("A1:A3", sameSheetRange.ListSourceRange);
                Assert.Null(sameSheetRange.ListSourceSheetName);
                Assert.Equal("B1:B3", Assert.Single(sameSheetRange.Ranges));

                Assert.Equal(2, inputSheet.DataValidations.Count);
                LegacyXlsDataValidation crossSheetRange = Assert.Single(inputSheet.DataValidations, validation => validation.ListSourceName == "ValidationList1");
                Assert.Equal("'Options'!$A$1:$A$3", Assert.Single(result.Workbook.DefinedNames, name => name.Name == "ValidationList1").Reference);
                Assert.Equal("B2:B5", Assert.Single(crossSheetRange.Ranges));

                LegacyXlsDataValidation namedRange = Assert.Single(inputSheet.DataValidations, validation => validation.ListSourceName == "StatusOptions");
                Assert.Equal("StatusOptions", namedRange.ListSourceName);
                Assert.Equal("C2:C5", Assert.Single(namedRange.Ranges));

                ExcelDataValidation projectedSameSheet = Assert.Single(result.Document.Sheets[0].GetDataValidations("B1:B3"));
                Assert.Equal(ExcelDataValidationType.List, projectedSameSheet.Type);
                Assert.Equal("=$A$1:$A$3", projectedSameSheet.Formula1);

                ExcelDataValidation projectedCrossSheet = Assert.Single(result.Document.Sheets[1].GetDataValidations("B2:B5"));
                Assert.Equal(ExcelDataValidationType.List, projectedCrossSheet.Type);
                Assert.Equal("=ValidationList1", projectedCrossSheet.Formula1);

                ExcelDataValidation projectedNamedRange = Assert.Single(result.Document.Sheets[1].GetDataValidations("C2:C5"));
                Assert.Equal(ExcelDataValidationType.List, projectedNamedRange.Type);
                Assert.Equal("=StatusOptions", projectedNamedRange.Formula1);
            } finally {
                TryDelete(openXmlPath);
                TryDelete(xlsOutputPath);
            }
        }

        [Fact]
        public void LegacyXls_ListsFromAnotherSheetKeepTheirCellsWhenRowsAndColumnsAreInserted() {
            using ExcelDocument created = ExcelDocument.Create();
            created.AddSheet("Data").Range("D1:D5").Validation().ListRange("A1:A5", "Options");
            created.AddSheet("Options");
            using ExcelDocument document = ExcelDocument.Load(new MemoryStream(created.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xls })));
            ExcelSheet data = document["Data"];

            data.InsertRows(1, 1);
            data.InsertColumns(1, 2);

            ExcelDataValidation rule = Assert.Single(data.GetDataValidations());
            Assert.Equal("F2:F6", rule.Range);
            Assert.Equal("'Options'!$A$1:$A$5", document.GetNamedRangeText(rule.Formula1!.TrimStart('='), data));
        }

        [Fact]
        public void LegacyXls_RelativeNamesStayTheSameAfterSavingAsXlsAgain() {
            string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xls");
            try {
                using (ExcelDocument created = ExcelDocument.Create()) {
                    created.AddSheet("Data").Range("D5:D9").Validation().ListRange("=A1:A3", "Options");
                    created.AddSheet("Options");
                    created.Save(path);
                }
                using ExcelDocument document = ExcelDocument.Load(path);
                string? before = document.GetNamedRangeText("ValidationList1", document["Data"]);
                Assert.Equal("'Options'!XFB1048573:XFB1048575", before);

                document.Save(path);

                Assert.Equal(before, document.GetNamedRangeText("ValidationList1", document["Data"]));
            } finally {
                TryDelete(path);
            }
        }

        [Fact]
        public void LegacyXls_NativeSave_RebasesListValidationRangeReferencesToSqrefAnchor() {
            string openXmlPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xlsx");
            string xlsOutputPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xls");

            try {
                using (ExcelDocument document = ExcelDocument.Create(openXmlPath)) {
                    ExcelSheet sheet = document.AddSheet("Validation");
                    sheet.Cell(1, 1).Value("Open");
                    sheet.Cell(2, 1).Value("Closed");
                    sheet.Cell(3, 1).Value("Pending");
                    sheet.Range("B1:B10").Validation().ListRange("=A1:A3");

                    document.Save(xlsOutputPath);
                }

                byte[] payload = Assert.Single(GetBiffRecordPayloads(xlsOutputPath, 0x01be));
                byte[] formulaTokens = ReadDataValidationFormulaTokens(payload, formulaIndex: 0);
                Assert.Contains((byte)0x2d, formulaTokens);
                Assert.DoesNotContain((byte)0x25, formulaTokens);

                int areaOffset = Array.IndexOf(formulaTokens, (byte)0x2d);
                Assert.True(areaOffset >= 0);
                Assert.Equal((ushort)0, ReadUInt16(formulaTokens, areaOffset + 1));
                Assert.Equal((ushort)2, ReadUInt16(formulaTokens, areaOffset + 3));
                Assert.Equal((ushort)0xffff, ReadUInt16(formulaTokens, areaOffset + 5));
                Assert.Equal((ushort)0xffff, ReadUInt16(formulaTokens, areaOffset + 7));

                using LegacyXlsLoadResult result = ExcelDocument.LoadLegacyXlsWithReport(xlsOutputPath);
                result.EnsureNoImportErrors();
                LegacyXlsDataValidation validation = Assert.Single(Assert.Single(result.Workbook.Worksheets).DataValidations);
                Assert.Equal("A1:A3", validation.ListSourceRange);
                ExcelDataValidation projectedValidation = Assert.Single(result.Document.Sheets[0].GetDataValidations("B1:B10"));
                Assert.Equal("=A1:A3", projectedValidation.Formula1);
            } finally {
                TryDelete(openXmlPath);
                TryDelete(xlsOutputPath);
            }
        }

        [Fact]
        public void LegacyXls_NativeSave_TreatsSingleCellDataValidationReferencesAsOneCellRanges() {
            string openXmlPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xlsx");
            string xlsOutputPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xls");

            try {
                using (ExcelDocument document = ExcelDocument.Create(openXmlPath)) {
                    ExcelSheet sheet = document.AddSheet("SingleDv");
                    sheet.Cell(1, 1).Value(3d);
                    sheet.Range("A1").Validation().WholeNumber(ExcelDataValidationOperator.Between, 1, 5);

                    document.Save(xlsOutputPath);
                }

                using LegacyXlsLoadResult result = ExcelDocument.LoadLegacyXlsWithReport(xlsOutputPath);
                result.EnsureNoImportErrors();
                Assert.False(result.HasUnsupportedFeatures, FormatUnsupportedFeatures(result.UnsupportedFeatures));

                LegacyXlsWorksheet legacySheet = Assert.Single(result.Workbook.Worksheets);
                LegacyXlsDataValidation validation = Assert.Single(legacySheet.DataValidations);
                Assert.Equal("A1", Assert.Single(validation.Ranges));
            } finally {
                TryDelete(openXmlPath);
                TryDelete(xlsOutputPath);
            }
        }

        [Fact]
        public void LegacyXls_NativeSave_WritesSheetRangeListDataValidations() {
            string openXmlPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xlsx");
            string xlsOutputPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xls");

            try {
                using (ExcelDocument document = ExcelDocument.Create(openXmlPath)) {
                    ExcelSheet input = document.AddSheet("Input");
                    ExcelSheet firstRegion = document.AddSheet("Region 1");
                    ExcelSheet secondRegion = document.AddSheet("Region 2");

                    firstRegion.Cell(1, 1).Value("North");
                    firstRegion.Cell(2, 1).Value("East");
                    secondRegion.Cell(1, 1).Value("South");
                    secondRegion.Cell(2, 1).Value("West");

                    input.Range("A1:A5").Validation().ListRange("$A$1:$A$2", "Region 1:Region 2");

                    document.Save(xlsOutputPath);
                }

                using LegacyXlsLoadResult result = ExcelDocument.LoadLegacyXlsWithReport(xlsOutputPath);
                result.EnsureNoImportErrors();
                Assert.False(result.HasUnsupportedFeatures, FormatUnsupportedFeatures(result.UnsupportedFeatures));

                LegacyXlsWorksheet inputSheet = result.Workbook.Worksheets[0];
                LegacyXlsDataValidation validation = Assert.Single(inputSheet.DataValidations);
                Assert.Equal(LegacyXlsDataValidationType.List, validation.Type);
                Assert.Equal(LegacyXlsDataValidationListSourceKind.DefinedName, validation.ListSourceKind);
                Assert.Equal("'Region 1:Region 2'!$A$1:$A$2", Assert.Single(result.Workbook.DefinedNames).Reference);
                Assert.Equal("A1:A5", Assert.Single(validation.Ranges));

                ExcelDataValidation projectedValidation = Assert.Single(result.Document.Sheets[0].GetDataValidations("A1:A5"));
                Assert.Equal(ExcelDataValidationType.List, projectedValidation.Type);
                Assert.Equal("=ValidationList1", projectedValidation.Formula1);
            } finally {
                TryDelete(openXmlPath);
                TryDelete(xlsOutputPath);
            }
        }

        [Fact]
        public void LegacyXls_NativeSave_WritesExternalWorkbookFormulaDataValidations() {
            string openXmlPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xlsx");
            string xlsOutputPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xls");

            try {
                using (ExcelDocument created = ExcelDocument.Create(openXmlPath)) {
                    ExcelSheet sheet = created.AddSheet("ExternalDv");
                    sheet.Cell(1, 1).Value("Amount");
                    sheet.Cell(2, 1).Value(5d);

                    using ExcelDocument document = SdkPackageSnapshot.EditAndLoad(created, package =>
                        package.WorkbookPart!.WorksheetParts.Single().Worksheet!.Append(new DocumentFormat.OpenXml.Spreadsheet.DataValidations(
                            new DocumentFormat.OpenXml.Spreadsheet.DataValidation(
                                new OpenXmlFormula1("COUNTIF('[Other.xlsx]Data'!$A$1:$A$3,\">0\")>0")) {
                                Type = OpenXmlDataValidationValues.Custom,
                                SequenceOfReferences = new DocumentFormat.OpenXml.ListValue<DocumentFormat.OpenXml.StringValue> { InnerText = "A2:A2" }
                            }) { Count = 1U }));

                    document.Save(xlsOutputPath);
                }

                using LegacyXlsLoadResult result = ExcelDocument.LoadLegacyXlsWithReport(xlsOutputPath);
                result.EnsureNoImportErrors();
                LegacyXlsExternalReference externalReference = Assert.Single(
                    result.Workbook.ExternalReferences,
                    reference => reference.Kind == LegacyXlsExternalReferenceKind.ExternalWorkbook);
                Assert.Equal("Other.xlsx", externalReference.Target);
                Assert.Equal(new[] { "Data" }, externalReference.SheetNames);

                LegacyXlsWorksheet legacySheet = Assert.Single(result.Workbook.Worksheets);
                LegacyXlsDataValidation validation = Assert.Single(legacySheet.DataValidations);
                Assert.Equal(LegacyXlsDataValidationType.Custom, validation.Type);
                // A rule can't refer to another workbook, so a name of the sheet does.
                Assert.Equal("ValidationFormula1", validation.Formula1);
                Assert.Equal("COUNTIF('[Other.xlsx]Data'!$A$1:$A$3,\">0\")>0", Assert.Single(result.Workbook.DefinedNames).Reference);
                Assert.Equal("A2", Assert.Single(validation.Ranges));
            } finally {
                TryDelete(openXmlPath);
                TryDelete(xlsOutputPath);
            }
        }

        [Fact]
        public void LegacyXls_NativeSave_WritesExternalDefinedNameDataValidations() {
            string openXmlPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xlsx");
            string xlsOutputPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xls");

            try {
                using (ExcelDocument created = ExcelDocument.Create(openXmlPath)) {
                    ExcelSheet sheet = created.AddSheet("ExternalDvName");
                    sheet.Cell(1, 1).Value("Amount");
                    sheet.Cell(2, 1).Value(5d);

                    using ExcelDocument document = SdkPackageSnapshot.EditAndLoad(created, package =>
                        package.WorkbookPart!.WorksheetParts.Single().Worksheet!.Append(new DocumentFormat.OpenXml.Spreadsheet.DataValidations(
                            new DocumentFormat.OpenXml.Spreadsheet.DataValidation(
                                new OpenXmlFormula1("COUNTIF([Other.xlsx]HasPositiveValues,\">0\")>0")) {
                                Type = OpenXmlDataValidationValues.Custom,
                                SequenceOfReferences = new DocumentFormat.OpenXml.ListValue<DocumentFormat.OpenXml.StringValue> { InnerText = "A2:A2" }
                            }) { Count = 1U }));

                    document.Save(xlsOutputPath);
                }

                using LegacyXlsLoadResult result = ExcelDocument.LoadLegacyXlsWithReport(xlsOutputPath);
                result.EnsureNoImportErrors();
                LegacyXlsExternalReference externalReference = Assert.Single(
                    result.Workbook.ExternalReferences,
                    reference => reference.Kind == LegacyXlsExternalReferenceKind.ExternalWorkbook);
                Assert.Equal("Other.xlsx", externalReference.Target);
                LegacyXlsExternalName externalName = Assert.Single(externalReference.ExternalNames);
                Assert.Equal("HasPositiveValues", externalName.Name);

                LegacyXlsWorksheet legacySheet = Assert.Single(result.Workbook.Worksheets);
                LegacyXlsDataValidation validation = Assert.Single(legacySheet.DataValidations);
                // A rule can't refer to another workbook, so a name of the sheet does.
                Assert.Equal("ValidationFormula1", validation.Formula1);
                Assert.Equal("COUNTIF('Other.xlsx'!HasPositiveValues,\">0\")>0", Assert.Single(result.Workbook.DefinedNames).Reference);
                Assert.Equal("A2", Assert.Single(validation.Ranges));
            } finally {
                TryDelete(openXmlPath);
                TryDelete(xlsOutputPath);
            }
        }

        [Fact]
        public void LegacyXls_NativeSave_WritesSheetScopedExternalDefinedNameDataValidations() {
            string openXmlPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xlsx");
            string xlsOutputPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xls");

            try {
                using (ExcelDocument created = ExcelDocument.Create(openXmlPath)) {
                    ExcelSheet sheet = created.AddSheet("ExternalDvName");
                    sheet.Cell(1, 1).Value("Amount");
                    sheet.Cell(2, 1).Value(5d);

                    using ExcelDocument document = SdkPackageSnapshot.EditAndLoad(created, package =>
                        package.WorkbookPart!.WorksheetParts.Single().Worksheet!.Append(new DocumentFormat.OpenXml.Spreadsheet.DataValidations(
                            new DocumentFormat.OpenXml.Spreadsheet.DataValidation(
                                new OpenXmlFormula1("COUNTIF('[Other.xlsx]Feb'!HasPositiveValues,\">0\")>0")) {
                                Type = OpenXmlDataValidationValues.Custom,
                                SequenceOfReferences = new DocumentFormat.OpenXml.ListValue<DocumentFormat.OpenXml.StringValue> { InnerText = "A2:A2" }
                            }) { Count = 1U }));

                    document.Save(xlsOutputPath);
                }

                using LegacyXlsLoadResult result = ExcelDocument.LoadLegacyXlsWithReport(xlsOutputPath);
                result.EnsureNoImportErrors();
                LegacyXlsExternalReference externalReference = Assert.Single(
                    result.Workbook.ExternalReferences,
                    reference => reference.Kind == LegacyXlsExternalReferenceKind.ExternalWorkbook);
                Assert.Equal("Other.xlsx", externalReference.Target);
                Assert.Equal(new[] { "Feb" }, externalReference.SheetNames);
                LegacyXlsExternalName externalName = Assert.Single(externalReference.ExternalNames);
                Assert.Equal("HasPositiveValues", externalName.Name);
                Assert.Equal(0, externalName.LocalSheetIndex);

                LegacyXlsWorksheet legacySheet = Assert.Single(result.Workbook.Worksheets);
                LegacyXlsDataValidation validation = Assert.Single(legacySheet.DataValidations);
                // A rule can't refer to another workbook, so a name of the sheet does.
                Assert.Equal("ValidationFormula1", validation.Formula1);
                Assert.Equal("COUNTIF('[Other.xlsx]Feb'!HasPositiveValues,\">0\")>0", Assert.Single(result.Workbook.DefinedNames).Reference);
                Assert.Equal("A2", Assert.Single(validation.Ranges));
            } finally {
                TryDelete(openXmlPath);
                TryDelete(xlsOutputPath);
            }
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksOversizedDataValidationFormulaPayloadsBeforeWriting() {
            AssertNativeXlsSaveNotSupportedAfterSheetEdit("data validation formula token payload lengths outside BIFF8 limits",
                sheet => sheet.Cell(1, 1).Value("Validated"),
                worksheetPart => {
                    string longLiteral = "\"" + new string('A', 255) + "\"";
                    string formula = string.Join("&", Enumerable.Repeat(longLiteral, 260));

                    var validation = new DocumentFormat.OpenXml.Spreadsheet.DataValidation(new OpenXmlFormula1(formula)) {
                        Type = OpenXmlDataValidationValues.Custom,
                        SequenceOfReferences = new DocumentFormat.OpenXml.ListValue<DocumentFormat.OpenXml.StringValue> { InnerText = "A1" }
                    };

                    worksheetPart.Worksheet!.Append(new DocumentFormat.OpenXml.Spreadsheet.DataValidations(validation) { Count = 1U });
                });
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksOversizedDataValidationTextPayloadsBeforeWriting() {
            AssertNativeXlsSaveNotSupported("data validation text payload lengths outside BIFF8 limits", (document, sheet) => {
                sheet.Cell(1, 1).Value("Validated");
                sheet.Range("A1:A1").Validation().CustomFormula("A1<>\"\"", errorMessage: new string('A', 33000));
            });
        }

        /// <summary>
        /// Saves a workbook authored by <paramref name="configure"/>, edits its only worksheet part with the SDK, loads the
        /// result and checks that the native XLS save rejects it without writing the file.
        /// </summary>
        private static void AssertNativeXlsSaveNotSupportedAfterSheetEdit(string expectedMessagePart, Action<ExcelSheet> configure,
            Action<DocumentFormat.OpenXml.Packaging.WorksheetPart> edit) {
            string xlsOutputPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xls");

            try {
                using ExcelDocument created = ExcelDocument.Create();
                configure(created.AddSheet("Unsupported"));
                using ExcelDocument document = SdkPackageSnapshot.EditAndLoad(created, package =>
                    edit(package.WorkbookPart!.WorksheetParts.Single()));

                OfficeConversionException exception = Assert.Throws<OfficeConversionException>(() => document.Save(xlsOutputPath));
                Assert.True(
                    Assert.Single(exception.Report.Diagnostics).Message.Contains(expectedMessagePart, StringComparison.OrdinalIgnoreCase),
                    exception.Message);
                Assert.False(File.Exists(xlsOutputPath));
            } finally {
                TryDelete(xlsOutputPath);
            }
        }
    }
}
