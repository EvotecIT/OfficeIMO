using OpenXmlConditionalFormatValues = DocumentFormat.OpenXml.Spreadsheet.ConditionalFormatValues;
using OpenXmlConditionalFormatting = DocumentFormat.OpenXml.Spreadsheet.ConditionalFormatting;
using OpenXmlConditionalFormattingOperatorValues = DocumentFormat.OpenXml.Spreadsheet.ConditionalFormattingOperatorValues;
using OpenXmlConditionalFormattingRule = DocumentFormat.OpenXml.Spreadsheet.ConditionalFormattingRule;
using OpenXmlFormula = DocumentFormat.OpenXml.Spreadsheet.Formula;
using OpenXmlTimePeriodValues = DocumentFormat.OpenXml.Spreadsheet.TimePeriodValues;
using OfficeIMO.Excel;
using OfficeIMO.Excel.LegacyXls;
using OfficeIMO.Excel.LegacyXls.Model;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Fact]
        public void LegacyXls_NativeSave_WritesAdditionalWorksheetConditionalFormattingOperators() {
            string openXmlPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xlsx");
            string xlsOutputPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xls");

            try {
                using (ExcelDocument document = ExcelDocument.Create(openXmlPath)) {
                    ExcelSheet sheet = document.AddSheet("MoreConditions");
                    for (int row = 1; row <= 6; row++) {
                        for (int column = 1; column <= 8; column++) {
                            sheet.Cell(row, column).SetValue(row * column);
                        }
                    }

                    sheet.Range("A2:A5").ConditionalFormat().CellIs(ExcelConditionalFormattingOperator.NotBetween, "2", "5");
                    sheet.Range("B2:B5").ConditionalFormat().CellIs(ExcelConditionalFormattingOperator.Equal, "8");
                    sheet.Range("C2:C5").ConditionalFormat().CellIs(ExcelConditionalFormattingOperator.NotEqual, "9");
                    sheet.Range("D2:D5").ConditionalFormat().CellIs(ExcelConditionalFormattingOperator.LessThan, "20");
                    sheet.Range("E2:E5").ConditionalFormat().CellIs(ExcelConditionalFormattingOperator.GreaterThanOrEqual, "15");
                    sheet.Range("F2:F3 H2:H3").ConditionalFormat().CellIs(ExcelConditionalFormattingOperator.LessThanOrEqual, "30");

                    document.Save(xlsOutputPath);
                }

                using LegacyXlsLoadResult result = ExcelDocument.LoadLegacyXlsWithReport(xlsOutputPath);
                result.EnsureNoImportErrors();
                Assert.False(result.HasUnsupportedFeatures, FormatUnsupportedFeatures(result.UnsupportedFeatures));

                LegacyXlsWorksheet legacySheet = Assert.Single(result.Workbook.Worksheets);
                Assert.Equal(6, legacySheet.ConditionalFormattings.Count);

                AssertCellIsRule(
                    legacySheet,
                    LegacyXlsConditionalFormattingOperator.NotBetween,
                    new[] { "A2:A5" },
                    "2",
                    "5");
                AssertCellIsRule(
                    legacySheet,
                    LegacyXlsConditionalFormattingOperator.Equal,
                    new[] { "B2:B5" },
                    "8",
                    null);
                AssertCellIsRule(
                    legacySheet,
                    LegacyXlsConditionalFormattingOperator.NotEqual,
                    new[] { "C2:C5" },
                    "9",
                    null);
                AssertCellIsRule(
                    legacySheet,
                    LegacyXlsConditionalFormattingOperator.LessThan,
                    new[] { "D2:D5" },
                    "20",
                    null);
                AssertCellIsRule(
                    legacySheet,
                    LegacyXlsConditionalFormattingOperator.GreaterThanOrEqual,
                    new[] { "E2:E5" },
                    "15",
                    null);
                AssertCellIsRule(
                    legacySheet,
                    LegacyXlsConditionalFormattingOperator.LessThanOrEqual,
                    new[] { "F2:F3", "H2:H3" },
                    "30",
                    null);

                ExcelSheet projectedSheet = result.Document.Sheets[0];
                AssertProjectedConditionalRule(projectedSheet, "A2:A5", nameof(OpenXmlConditionalFormattingOperatorValues.NotBetween), new[] { "2", "5" });
                AssertProjectedConditionalRule(projectedSheet, "B2:B5", nameof(OpenXmlConditionalFormattingOperatorValues.Equal), new[] { "8" });
                AssertProjectedConditionalRule(projectedSheet, "C2:C5", nameof(OpenXmlConditionalFormattingOperatorValues.NotEqual), new[] { "9" });
                AssertProjectedConditionalRule(projectedSheet, "D2:D5", nameof(OpenXmlConditionalFormattingOperatorValues.LessThan), new[] { "20" });
                AssertProjectedConditionalRule(projectedSheet, "E2:E5", nameof(OpenXmlConditionalFormattingOperatorValues.GreaterThanOrEqual), new[] { "15" });
                ExcelConditionalFormattingInfo projectedMultiRange = Assert.Single(projectedSheet.GetConditionalFormattingRules("F2:F3"));
                Assert.Equal("F2:F3 H2:H3", projectedMultiRange.Range);
                Assert.Equal(nameof(OpenXmlConditionalFormattingOperatorValues.LessThanOrEqual), projectedMultiRange.Operator);
                Assert.Equal(new[] { "30" }, projectedMultiRange.Formulas);
            } finally {
                TryDelete(openXmlPath);
                TryDelete(xlsOutputPath);
            }
        }

        [Fact]
        public void LegacyXls_NativeSave_WritesConditionalFormattingStopIfTrueExtensions() {
            string openXmlPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xlsx");
            string xlsOutputPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xls");

            try {
                using (ExcelDocument document = ExcelDocument.Create(openXmlPath)) {
                    ExcelSheet sheet = document.AddSheet("CfStop");
                    sheet.Cell(1, 1).SetValue(1d);
                    sheet.Cell(2, 1).SetValue(5d);
                    sheet.Cell(3, 1).SetValue(10d);

                    sheet.Range("A1:A3").ConditionalFormat().CellIs(ExcelConditionalFormattingOperator.GreaterThan, "3", null, stopIfTrue: true);

                    document.Save(xlsOutputPath);
                }

                using LegacyXlsLoadResult result = ExcelDocument.LoadLegacyXlsWithReport(xlsOutputPath);
                result.EnsureNoImportErrors();
                Assert.False(result.HasUnsupportedFeatures, FormatUnsupportedFeatures(result.UnsupportedFeatures));

                LegacyXlsWorksheet legacySheet = Assert.Single(result.Workbook.Worksheets);
                LegacyXlsConditionalFormatting rule = Assert.Single(legacySheet.ConditionalFormattings);
                Assert.Equal(LegacyXlsConditionalFormattingType.CellIs, rule.Type);
                Assert.Equal(LegacyXlsConditionalFormattingOperator.GreaterThan, rule.Operator);
                Assert.Equal("3", rule.Formula1);
                Assert.True(rule.StopIfTrue);
                Assert.Equal(1, rule.Priority);

                LegacyXlsConditionalFormattingExtensionRecord extension = Assert.Single(legacySheet.ConditionalFormattingExtensions);
                Assert.True(extension.MatchedRule);
                Assert.Equal((ushort?)1, extension.HeaderId);
                Assert.Equal((ushort?)0, extension.RuleIndex);
                Assert.Equal(rule.Priority, extension.Priority);
                Assert.True(extension.StopIfTrue);
                Assert.False(extension.HasUnprojectedFormatting);

                ExcelConditionalFormattingInfo projectedRule = Assert.Single(result.Document.Sheets[0].GetConditionalFormattingRules("A1:A3"));
                Assert.Equal(nameof(OpenXmlConditionalFormattingOperatorValues.GreaterThan), projectedRule.Operator);
                Assert.True(projectedRule.StopIfTrue);
                Assert.Equal(rule.Priority, projectedRule.Priority);
            } finally {
                TryDelete(openXmlPath);
                TryDelete(xlsOutputPath);
            }
        }

        [Fact]
        public void LegacyXls_NativeSave_TreatsSingleCellConditionalFormattingReferencesAsOneCellRanges() {
            string openXmlPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xlsx");
            string xlsOutputPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xls");

            try {
                using (ExcelDocument document = ExcelDocument.Create(openXmlPath)) {
                    ExcelSheet sheet = document.AddSheet("SingleCf");
                    sheet.Cell(1, 1).SetValue(3d);
                    sheet.Range("A1").ConditionalFormat().CellIs(ExcelConditionalFormattingOperator.GreaterThan, "1");

                    document.Save(xlsOutputPath);
                }

                using LegacyXlsLoadResult result = ExcelDocument.LoadLegacyXlsWithReport(xlsOutputPath);
                result.EnsureNoImportErrors();
                Assert.False(result.HasUnsupportedFeatures, FormatUnsupportedFeatures(result.UnsupportedFeatures));

                LegacyXlsWorksheet legacySheet = Assert.Single(result.Workbook.Worksheets);
                LegacyXlsConditionalFormatting rule = Assert.Single(legacySheet.ConditionalFormattings);
                Assert.Equal("A1", Assert.Single(rule.Ranges));
            } finally {
                TryDelete(openXmlPath);
                TryDelete(xlsOutputPath);
            }
        }

        [Fact]
        public void LegacyXls_NativeSave_WritesFormulaBackedConditionalFormattingRuleTypes() {
            string openXmlPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xlsx");
            string xlsOutputPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xls");

            try {
                using (ExcelDocument document = ExcelDocument.Create(openXmlPath)) {
                    ExcelSheet sheet = document.AddSheet("CfExpressions");
                    sheet.Cell(1, 1).SetValue("Ready");
                    sheet.Cell(2, 1).SetValue("Blocked");
                    sheet.Cell(3, 1).SetValue("Ready");
                    sheet.Cell(1, 2).SetValue(string.Empty);
                    sheet.Cell(2, 2).SetValue("Filled");
                    sheet.Cell(1, 3).SetValue("#N/A");
                    sheet.Cell(2, 3).SetValue("Ok");

                    sheet.Range("A1:A3").ConditionalFormat().Text(ExcelConditionalFormatType.ContainsText, "Ready");
                    sheet.Range("B1:B3").ConditionalFormat().Blanks();
                    sheet.Range("C1:C3").ConditionalFormat().Errors(containsErrors: false);

                    document.Save(xlsOutputPath);
                }

                using LegacyXlsLoadResult result = ExcelDocument.LoadLegacyXlsWithReport(xlsOutputPath);
                result.EnsureNoImportErrors();
                Assert.False(result.HasUnsupportedFeatures, FormatUnsupportedFeatures(result.UnsupportedFeatures));

                LegacyXlsWorksheet legacySheet = Assert.Single(result.Workbook.Worksheets);
                Assert.Equal(3, legacySheet.ConditionalFormattings.Count);
                Assert.All(legacySheet.ConditionalFormattings, rule => Assert.Equal(LegacyXlsConditionalFormattingType.Formula, rule.Type));
                Assert.Contains(legacySheet.ConditionalFormattings, rule => rule.Ranges.Single() == "A1:A3" && rule.Formula1 == "NOT(ISERROR(SEARCH(\"Ready\",A1)))");
                Assert.Contains(legacySheet.ConditionalFormattings, rule => rule.Ranges.Single() == "B1:B3" && rule.Formula1 == "LEN(TRIM(B1))=0");
                Assert.Contains(legacySheet.ConditionalFormattings, rule => rule.Ranges.Single() == "C1:C3" && rule.Formula1 == "NOT(ISERROR(C1))");

                ExcelSheet projectedSheet = result.Document.Sheets[0];
                AssertProjectedExpressionRule(projectedSheet, "A1:A3", "NOT(ISERROR(SEARCH(\"Ready\",A1)))");
                AssertProjectedExpressionRule(projectedSheet, "B1:B3", "LEN(TRIM(B1))=0");
                AssertProjectedExpressionRule(projectedSheet, "C1:C3", "NOT(ISERROR(C1))");
            } finally {
                TryDelete(openXmlPath);
                TryDelete(xlsOutputPath);
            }
        }

        [Fact]
        public void LegacyXls_NativeSave_WritesExternalWorkbookFormulaConditionalFormatting() {
            string openXmlPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xlsx");
            string xlsOutputPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xls");

            try {
                using (ExcelDocument document = ExcelDocument.Create(openXmlPath)) {
                    ExcelSheet sheet = document.AddSheet("ExternalCf");
                    sheet.Cell(1, 1).SetValue(5d);

                    using ExcelDocument edited = SdkPackageSnapshot.EditAndLoad(document, package =>
                        package.WorkbookPart!.WorksheetParts.Single().Worksheet!.Append(new OpenXmlConditionalFormatting(
                            new OpenXmlConditionalFormattingRule(
                                new OpenXmlFormula("COUNTIF('[Other.xlsx]Data'!$A$1:$A$3,\">0\")>0")) {
                                Type = OpenXmlConditionalFormatValues.Expression,
                                Priority = 1
                            }) {
                            SequenceOfReferences = new DocumentFormat.OpenXml.ListValue<DocumentFormat.OpenXml.StringValue> { InnerText = "A1:A1" }
                        }));

                    edited.Save(xlsOutputPath);
                }

                using LegacyXlsLoadResult result = ExcelDocument.LoadLegacyXlsWithReport(xlsOutputPath);
                result.EnsureNoImportErrors();
                LegacyXlsExternalReference externalReference = Assert.Single(
                    result.Workbook.ExternalReferences,
                    reference => reference.Kind == LegacyXlsExternalReferenceKind.ExternalWorkbook);
                Assert.Equal("Other.xlsx", externalReference.Target);
                Assert.Equal(new[] { "Data" }, externalReference.SheetNames);

                LegacyXlsWorksheet legacySheet = Assert.Single(result.Workbook.Worksheets);
                LegacyXlsConditionalFormatting rule = Assert.Single(legacySheet.ConditionalFormattings);
                Assert.Equal(LegacyXlsConditionalFormattingType.Formula, rule.Type);
                Assert.Equal("COUNTIF('[Other.xlsx]Data'!$A$1:$A$3,\">0\")>0", rule.Formula1);
                Assert.Equal("A1", Assert.Single(rule.Ranges));
            } finally {
                TryDelete(openXmlPath);
                TryDelete(xlsOutputPath);
            }
        }

        [Fact]
        public void LegacyXls_NativeSave_WritesExternalDefinedNameConditionalFormatting() {
            string openXmlPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xlsx");
            string xlsOutputPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xls");

            try {
                using (ExcelDocument document = ExcelDocument.Create(openXmlPath)) {
                    ExcelSheet sheet = document.AddSheet("ExternalCfName");
                    sheet.Cell(1, 1).SetValue(5d);

                    using ExcelDocument edited = SdkPackageSnapshot.EditAndLoad(document, package =>
                        package.WorkbookPart!.WorksheetParts.Single().Worksheet!.Append(new OpenXmlConditionalFormatting(
                            new OpenXmlConditionalFormattingRule(
                                new OpenXmlFormula("COUNTIF([Other.xlsx]HasPositiveValues,\">0\")>0")) {
                                Type = OpenXmlConditionalFormatValues.Expression,
                                Priority = 1
                            }) {
                            SequenceOfReferences = new DocumentFormat.OpenXml.ListValue<DocumentFormat.OpenXml.StringValue> { InnerText = "A1:A1" }
                        }));

                    edited.Save(xlsOutputPath);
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
                LegacyXlsConditionalFormatting rule = Assert.Single(legacySheet.ConditionalFormattings);
                Assert.Equal(LegacyXlsConditionalFormattingType.Formula, rule.Type);
                Assert.Equal("COUNTIF('Other.xlsx'!HasPositiveValues,\">0\")>0", rule.Formula1);
                Assert.Equal("A1", Assert.Single(rule.Ranges));
            } finally {
                TryDelete(openXmlPath);
                TryDelete(xlsOutputPath);
            }
        }

        [Fact]
        public void LegacyXls_NativeSave_WritesSheetScopedExternalDefinedNameConditionalFormatting() {
            string openXmlPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xlsx");
            string xlsOutputPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xls");

            try {
                using (ExcelDocument document = ExcelDocument.Create(openXmlPath)) {
                    ExcelSheet sheet = document.AddSheet("ExternalCfName");
                    sheet.Cell(1, 1).SetValue(5d);

                    using ExcelDocument edited = SdkPackageSnapshot.EditAndLoad(document, package =>
                        package.WorkbookPart!.WorksheetParts.Single().Worksheet!.Append(new OpenXmlConditionalFormatting(
                            new OpenXmlConditionalFormattingRule(
                                new OpenXmlFormula("COUNTIF('[Other.xlsx]Feb'!HasPositiveValues,\">0\")>0")) {
                                Type = OpenXmlConditionalFormatValues.Expression,
                                Priority = 1
                            }) {
                            SequenceOfReferences = new DocumentFormat.OpenXml.ListValue<DocumentFormat.OpenXml.StringValue> { InnerText = "A1:A1" }
                        }));

                    edited.Save(xlsOutputPath);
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
                LegacyXlsConditionalFormatting rule = Assert.Single(legacySheet.ConditionalFormattings);
                Assert.Equal(LegacyXlsConditionalFormattingType.Formula, rule.Type);
                Assert.Equal("COUNTIF('[Other.xlsx]Feb'!HasPositiveValues,\">0\")>0", rule.Formula1);
                Assert.Equal("A1", Assert.Single(rule.Ranges));
            } finally {
                TryDelete(openXmlPath);
                TryDelete(xlsOutputPath);
            }
        }

        [Fact]
        public void LegacyXls_NativeSave_BlocksOversizedConditionalFormattingFormulaPayloadsBeforeWriting() {
            string xlsOutputPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xls");
            try {
                using ExcelDocument document = ExcelDocument.Create();
                ExcelSheet sheet = document.AddSheet("Unsupported");
                sheet.Cell(1, 1).SetValue("Conditioned");
                string longLiteral = "\"" + new string('A', 255) + "\"";
                string formula = string.Join("&", Enumerable.Repeat(longLiteral, 260));

                sheet.Range("A1:A1").ConditionalFormat().Formula("A1<>\"\"");
                using ExcelDocument edited = SdkPackageSnapshot.EditAndLoad(document, package => {
                    OpenXmlConditionalFormattingRule rule = package.WorkbookPart!.WorksheetParts.Single().Worksheet!
                        .Elements<OpenXmlConditionalFormatting>()
                        .Last()
                        .Elements<OpenXmlConditionalFormattingRule>()
                        .Single();
                    rule.Priority = null;
                    rule.GetFirstChild<OpenXmlFormula>()!.Text = formula;
                });

                NotSupportedException exception = Assert.Throws<NotSupportedException>(() => edited.Save(xlsOutputPath));
                Assert.Contains("conditional formatting formula token payload lengths outside BIFF8 limits", exception.Message, StringComparison.OrdinalIgnoreCase);
                Assert.False(File.Exists(xlsOutputPath));
            } finally {
                TryDelete(xlsOutputPath);
            }
        }

        [Fact]
        public void LegacyXls_NativeSave_WritesAggregateConditionalFormattingRuleTypesAsExpressions() {
            string openXmlPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xlsx");
            string xlsOutputPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xls");

            try {
                using (ExcelDocument document = ExcelDocument.Create(openXmlPath)) {
                    ExcelSheet sheet = document.AddSheet("CfAggregates");
                    for (int row = 1; row <= 5; row++) {
                        sheet.Cell(row, 1).SetValue(row == 5 ? 2 : row);
                        sheet.Cell(row, 2).SetValue(row);
                        sheet.Cell(row, 3).SetValue(row * 10);
                        sheet.Cell(row, 4).SetValue(row * 10);
                        sheet.Cell(row, 5).SetValue(row * 10);
                        sheet.Cell(row, 6).SetValue(row * 10);
                        sheet.Cell(row, 7).SetValue(row * 10);
                        sheet.Cell(row, 8).SetValue(row * 10);
                    }

                    sheet.Range("A1:A5").ConditionalFormat().DuplicateValues();
                    sheet.Range("B1:B5").ConditionalFormat().UniqueValues();
                    sheet.Range("C1:C5").ConditionalFormat().AboveAverage();
                    sheet.Range("D1:D5").ConditionalFormat().AboveAverage(aboveAverage: false, equalAverage: true, standardDeviation: 1);
                    sheet.Range("E1:E5").ConditionalFormat().TopBottom(rank: 2);
                    sheet.Range("F1:F5").ConditionalFormat().TopBottom(rank: 2, bottom: true);
                    sheet.Range("G1:G5").ConditionalFormat().TopBottom(rank: 40, percent: true);
                    sheet.Range("H1:H5").ConditionalFormat().TopBottom(rank: 40, bottom: true, percent: true);

                    document.Save(xlsOutputPath);
                }

                using LegacyXlsLoadResult result = ExcelDocument.LoadLegacyXlsWithReport(xlsOutputPath);
                result.EnsureNoImportErrors();
                Assert.False(result.HasUnsupportedFeatures, FormatUnsupportedFeatures(result.UnsupportedFeatures));

                LegacyXlsWorksheet legacySheet = Assert.Single(result.Workbook.Worksheets);
                Assert.Equal(8, legacySheet.ConditionalFormattings.Count);
                Assert.All(legacySheet.ConditionalFormattings, rule => Assert.Equal(LegacyXlsConditionalFormattingType.Formula, rule.Type));
                Assert.Contains(legacySheet.ConditionalFormattings, rule => rule.Ranges.Single() == "A1:A5" && rule.Formula1 == "COUNTIF($A$1:$A$5,A1)>1");
                Assert.Contains(legacySheet.ConditionalFormattings, rule => rule.Ranges.Single() == "B1:B5" && rule.Formula1 == "COUNTIF($B$1:$B$5,B1)=1");
                Assert.Contains(legacySheet.ConditionalFormattings, rule => rule.Ranges.Single() == "C1:C5" && rule.Formula1 == "C1>AVERAGE($C$1:$C$5)");
                Assert.Contains(legacySheet.ConditionalFormattings, rule => rule.Ranges.Single() == "D1:D5" && rule.Formula1 == "D1<=AVERAGE($D$1:$D$5)-1*STDEV($D$1:$D$5)");
                Assert.Contains(legacySheet.ConditionalFormattings, rule => rule.Ranges.Single() == "E1:E5" && rule.Formula1 == "E1>=LARGE($E$1:$E$5,2)");
                Assert.Contains(legacySheet.ConditionalFormattings, rule => rule.Ranges.Single() == "F1:F5" && rule.Formula1 == "F1<=SMALL($F$1:$F$5,2)");
                Assert.Contains(legacySheet.ConditionalFormattings, rule => rule.Ranges.Single() == "G1:G5" && rule.Formula1 == "G1>=LARGE($G$1:$G$5,ROUNDUP(COUNT($G$1:$G$5)*40/100,0))");
                Assert.Contains(legacySheet.ConditionalFormattings, rule => rule.Ranges.Single() == "H1:H5" && rule.Formula1 == "H1<=SMALL($H$1:$H$5,ROUNDUP(COUNT($H$1:$H$5)*40/100,0))");

                ExcelSheet projectedSheet = result.Document.Sheets[0];
                AssertProjectedExpressionRule(projectedSheet, "A1:A5", "COUNTIF($A$1:$A$5,A1)>1");
                AssertProjectedExpressionRule(projectedSheet, "B1:B5", "COUNTIF($B$1:$B$5,B1)=1");
                AssertProjectedExpressionRule(projectedSheet, "C1:C5", "C1>AVERAGE($C$1:$C$5)");
                AssertProjectedExpressionRule(projectedSheet, "D1:D5", "D1<=AVERAGE($D$1:$D$5)-1*STDEV($D$1:$D$5)");
                AssertProjectedExpressionRule(projectedSheet, "E1:E5", "E1>=LARGE($E$1:$E$5,2)");
                AssertProjectedExpressionRule(projectedSheet, "F1:F5", "F1<=SMALL($F$1:$F$5,2)");
                AssertProjectedExpressionRule(projectedSheet, "G1:G5", "G1>=LARGE($G$1:$G$5,ROUNDUP(COUNT($G$1:$G$5)*40/100,0))");
                AssertProjectedExpressionRule(projectedSheet, "H1:H5", "H1<=SMALL($H$1:$H$5,ROUNDUP(COUNT($H$1:$H$5)*40/100,0))");
            } finally {
                TryDelete(openXmlPath);
                TryDelete(xlsOutputPath);
            }
        }

        [Fact]
        public void LegacyXls_NativeSave_WritesConditionalFormattingFormulasWithNamesAndSheetRanges() {
            string openXmlPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xlsx");
            string xlsOutputPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xls");

            try {
                using (ExcelDocument document = ExcelDocument.Create(openXmlPath)) {
                    ExcelSheet input = document.AddSheet("Input");
                    ExcelSheet firstRegion = document.AddSheet("Region 1");
                    ExcelSheet secondRegion = document.AddSheet("Region 2");

                    input.Cell(1, 1).SetValue(5d);
                    firstRegion.Cell(1, 1).SetValue(1d);
                    firstRegion.Cell(2, 1).SetValue(2d);
                    secondRegion.Cell(1, 1).SetValue(3d);
                    secondRegion.Cell(2, 1).SetValue(4d);

                    document.SetNamedRange("Threshold", "'Input'!$A$1", save: false);
                    input.Range("B1:B2").ConditionalFormat().Formula("SUM(Threshold,'Region 1:Region 2'!$A$1:$A$2)>0");

                    document.Save(xlsOutputPath);
                }

                using LegacyXlsLoadResult result = ExcelDocument.LoadLegacyXlsWithReport(xlsOutputPath);
                result.EnsureNoImportErrors();
                Assert.False(result.HasUnsupportedFeatures, FormatUnsupportedFeatures(result.UnsupportedFeatures));

                const string expectedFormula = "SUM(Threshold,'Region 1:Region 2'!$A$1:$A$2)>0";
                LegacyXlsWorksheet legacySheet = result.Workbook.Worksheets[0];
                LegacyXlsConditionalFormatting rule = Assert.Single(legacySheet.ConditionalFormattings);
                Assert.Equal(LegacyXlsConditionalFormattingType.Formula, rule.Type);
                Assert.Equal(new[] { "B1:B2" }, rule.Ranges.ToArray());
                Assert.Equal(expectedFormula, rule.Formula1);

                AssertProjectedExpressionRule(result.Document.Sheets[0], "B1:B2", expectedFormula);
            } finally {
                TryDelete(openXmlPath);
                TryDelete(xlsOutputPath);
            }
        }

        [Theory]
        [MemberData(nameof(LegacyXlsTimePeriodConditionalFormattingCases))]
        public void LegacyXls_NativeSave_WritesSupportedTimePeriodConditionalFormatting(ExcelConditionalTimePeriod timePeriod, string expectedFormula) {
            string openXmlPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xlsx");
            string xlsOutputPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xls");

            try {
                using (ExcelDocument document = ExcelDocument.Create(openXmlPath)) {
                    ExcelSheet sheet = document.AddSheet("CfTime");
                    sheet.Cell(1, 1).SetValue(new DateTime(2026, 6, 27));
                    sheet.Cell(2, 1).SetValue(new DateTime(2026, 6, 26));
                    sheet.Range("A1:A2").ConditionalFormat().TimePeriod(timePeriod);

                    document.Save(xlsOutputPath);
                }

                using LegacyXlsLoadResult result = ExcelDocument.LoadLegacyXlsWithReport(xlsOutputPath);
                result.EnsureNoImportErrors();
                Assert.False(result.HasUnsupportedFeatures, FormatUnsupportedFeatures(result.UnsupportedFeatures));

                LegacyXlsWorksheet legacySheet = Assert.Single(result.Workbook.Worksheets);
                LegacyXlsConditionalFormatting rule = Assert.Single(legacySheet.ConditionalFormattings);
                Assert.Equal(LegacyXlsConditionalFormattingType.Formula, rule.Type);
                Assert.Equal(new[] { "A1:A2" }, rule.Ranges.ToArray());
                Assert.Equal(expectedFormula, rule.Formula1);

                AssertProjectedExpressionRule(result.Document.Sheets[0], "A1:A2", expectedFormula);
            } finally {
                TryDelete(openXmlPath);
                TryDelete(xlsOutputPath);
            }
        }

        public static IEnumerable<object[]> LegacyXlsTimePeriodConditionalFormattingCases {
            get {
                yield return new object[] { ExcelConditionalTimePeriod.Yesterday, "FLOOR(A1,1)=TODAY()-1" };
                yield return new object[] { ExcelConditionalTimePeriod.Today, "FLOOR(A1,1)=TODAY()" };
                yield return new object[] { ExcelConditionalTimePeriod.Tomorrow, "FLOOR(A1,1)=TODAY()+1" };
                yield return new object[] { ExcelConditionalTimePeriod.Last7Days, "AND(TODAY()-FLOOR(A1,1)<=6,FLOOR(A1,1)<=TODAY())" };
                yield return new object[] { ExcelConditionalTimePeriod.LastWeek, "AND(FLOOR(A1,1)>=TODAY()-WEEKDAY(TODAY(),2)-6,FLOOR(A1,1)<=TODAY()-WEEKDAY(TODAY(),2))" };
                yield return new object[] { ExcelConditionalTimePeriod.ThisWeek, "AND(FLOOR(A1,1)>=TODAY()-WEEKDAY(TODAY(),2)+1,FLOOR(A1,1)<=TODAY()-WEEKDAY(TODAY(),2)+7)" };
                yield return new object[] { ExcelConditionalTimePeriod.NextWeek, "AND(FLOOR(A1,1)>=TODAY()-WEEKDAY(TODAY(),2)+8,FLOOR(A1,1)<=TODAY()-WEEKDAY(TODAY(),2)+14)" };
                yield return new object[] { ExcelConditionalTimePeriod.LastMonth, "AND(FLOOR(A1,1)>=DATE(YEAR(TODAY()),MONTH(TODAY())-1,1),FLOOR(A1,1)<DATE(YEAR(TODAY()),MONTH(TODAY()),1))" };
                yield return new object[] { ExcelConditionalTimePeriod.ThisMonth, "AND(FLOOR(A1,1)>=DATE(YEAR(TODAY()),MONTH(TODAY()),1),FLOOR(A1,1)<DATE(YEAR(TODAY()),MONTH(TODAY())+1,1))" };
                yield return new object[] { ExcelConditionalTimePeriod.NextMonth, "AND(FLOOR(A1,1)>=DATE(YEAR(TODAY()),MONTH(TODAY())+1,1),FLOOR(A1,1)<DATE(YEAR(TODAY()),MONTH(TODAY())+2,1))" };
            }
        }

        private static void AssertCellIsRule(
            LegacyXlsWorksheet legacySheet,
            LegacyXlsConditionalFormattingOperator @operator,
            string[] ranges,
            string formula1,
            string? formula2) {
            LegacyXlsConditionalFormatting rule = Assert.Single(legacySheet.ConditionalFormattings, candidate =>
                candidate.Type == LegacyXlsConditionalFormattingType.CellIs
                && candidate.Operator == @operator);
            Assert.Equal(ranges, rule.Ranges.ToArray());
            Assert.Equal(formula1, rule.Formula1);
            Assert.Equal(formula2, rule.Formula2);
        }

        private static void AssertProjectedConditionalRule(
            ExcelSheet sheet,
            string range,
            string @operator,
            string[] formulas) {
            ExcelConditionalFormattingInfo rule = Assert.Single(sheet.GetConditionalFormattingRules(range));
            Assert.Equal("CellIs", rule.Type);
            Assert.Equal(@operator, rule.Operator);
            Assert.Equal(formulas, rule.Formulas);
        }

        private static void AssertProjectedExpressionRule(ExcelSheet sheet, string range, string formula) {
            ExcelConditionalFormattingInfo rule = Assert.Single(sheet.GetConditionalFormattingRules(range));
            Assert.Equal(nameof(OpenXmlConditionalFormatValues.Expression), rule.Type);
            Assert.Equal(new[] { formula }, rule.Formulas);
        }
    }
}
