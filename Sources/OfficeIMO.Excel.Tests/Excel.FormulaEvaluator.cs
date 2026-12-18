using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Fact]
        public void Test_FormulaEvaluator_PreservesRoundTripPrecisionInCachedNumbers() {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelFormulaEvaluator.RoundTripPrecision.xlsx");

            using (ExcelDocument document = ExcelDocument.Create(filePath)) {
                ExcelSheet sheet = document.AddSheet("Precision");
                sheet.Cell(1, 1).Formula("1/7");

                Assert.Equal(1, document.Calculate());
                string cached = Assert.Single(sheet.InspectFormulas().Formulas).CachedValue!;
                Assert.Equal(1d / 7d, double.Parse(cached, System.Globalization.CultureInfo.InvariantCulture));
                document.Save();
            }

            using (ExcelDocument document = ExcelDocument.Load(filePath, new ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                Assert.Empty(document.ValidateDocument());
            }
        }

        [Fact]
        public void Test_FormulaEvaluator_CalculatesIndexAndExactMatch() {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelFormulaEvaluator.IndexMatch.xlsx");

            using (ExcelDocument document = ExcelDocument.Create(filePath)) {
                ExcelSheet sheet = document.AddSheet("Sales");
                sheet.Cell(1, 1).Value("Region");
                sheet.Cell(1, 2).Value("Amount");
                sheet.Cell(2, 1).Value("EU");
                sheet.Cell(2, 2).Value(10d);
                sheet.Cell(3, 1).Value("US");
                sheet.Cell(3, 2).Value(20d);
                sheet.Cell(4, 1).Value("APAC");
                sheet.Cell(4, 2).Value(30d);
                sheet.Cell(6, 1).Formula("MATCH(\"US\",A2:A4,0)");
                sheet.Cell(7, 1).Formula("INDEX(B2:B4,MATCH(\"APAC\",A2:A4,0))");
                sheet.Cell(8, 1).Formula("INDEX(A2:B4,2,1)");
                sheet.Cell(9, 1).Formula("INDEX(A1:B1,2)");

                ExcelFormulaInspection before = sheet.InspectFormulas();
                Assert.Equal(4, before.TotalFormulas);
                Assert.Equal(4, before.SupportedFormulas);
                Assert.Contains("INDEX", before.Capabilities.SupportedFunctions);
                Assert.Contains("MATCH", before.Capabilities.SupportedFunctions);

                Assert.Equal(4, document.Calculate());
                ExcelFormulaInspection after = document.InspectFormulas();
                Assert.Contains(after.Formulas, formula => formula.CellReference == "A6" && formula.CachedValue == "2");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "A7" && formula.CachedValue == "30");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "A8" && formula.CachedValue == "US");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "A9" && formula.CachedValue == "Amount");
                document.Save();
            }

            using (ExcelDocument document = ExcelDocument.Load(filePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                Assert.Empty(document.ValidateDocument());
            }
        }

        [Fact]
        public void Test_FormulaEvaluator_CalculatesTypedLookupShapeErrors() {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelFormulaEvaluator.IndexMatchUnsupported.xlsx");

            using (ExcelDocument document = ExcelDocument.Create(filePath)) {
                ExcelSheet sheet = document.AddSheet("Sales");
                sheet.Cell(1, 1).Value("EU");
                sheet.Cell(1, 2).Value("US");
                sheet.Cell(2, 1).Value(10d);
                sheet.Cell(2, 2).Value(20d);
                sheet.Cell(4, 1).Formula("INDEX(A1:B2,2)");
                sheet.Cell(5, 1).Formula("MATCH(\"US\",A1:B2,0)");
                sheet.Cell(6, 1).Formula("MATCH(\"ZZ\",A1:B1,1)");

                ExcelFormulaInspection inspection = sheet.InspectFormulas();

                Assert.Equal(3, inspection.TotalFormulas);
                Assert.Equal(3, inspection.SupportedFormulas);
                Assert.True(inspection.Formulas.Single(formula => formula.CellReference == "A4").IsSupportedByOfficeIMO);
                Assert.Equal(3, document.Calculate());
                AssertFormulaCache(sheet, 4, 1, "#REF!");
                AssertFormulaCache(sheet, 5, 1, "#N/A");
                AssertFormulaCache(sheet, 6, 1, "2");
            }
        }

        [Fact]
        public void Test_FormulaEvaluator_CalculatesApproximateLookupReportFunctions() {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelFormulaEvaluator.ApproximateLookup.xlsx");

            using (ExcelDocument document = ExcelDocument.Create(filePath)) {
                ExcelSheet sheet = document.AddSheet("Lookup");
                sheet.Cell(1, 1).Value(10d);
                sheet.Cell(2, 1).Value(20d);
                sheet.Cell(3, 1).Value(30d);
                sheet.Cell(4, 1).Value(40d);
                sheet.Cell(1, 2).Value("Low");
                sheet.Cell(2, 2).Value("Mid");
                sheet.Cell(3, 2).Value("High");
                sheet.Cell(4, 2).Value("Top");
                sheet.Cell(1, 3).Value("East");
                sheet.Cell(2, 3).Value("West");
                sheet.Cell(3, 3).Value("East");
                sheet.Cell(4, 3).Value("North");
                sheet.Cell(1, 4).Value(40d);
                sheet.Cell(2, 4).Value(30d);
                sheet.Cell(3, 4).Value(20d);
                sheet.Cell(4, 4).Value(10d);

                sheet.Cell(1, 5).Formula("MATCH(25,A1:A4,1)");
                sheet.Cell(2, 5).Formula("MATCH(25,D1:D4,-1)");
                sheet.Cell(3, 5).Formula("MATCH(30,A1:A4)");
                sheet.Cell(4, 5).Formula("XMATCH(\"East\",C1:C4,0,-1)");
                sheet.Cell(5, 5).Formula("XMATCH(25,A1:A4,-1)");
                sheet.Cell(6, 5).Formula("XMATCH(25,A1:A4,1)");
                sheet.Cell(7, 5).Formula("XLOOKUP(25,A1:A4,B1:B4,\"Missing\",-1)");
                sheet.Cell(8, 5).Formula("XLOOKUP(25,A1:A4,B1:B4,\"Missing\",1)");
                sheet.Cell(9, 5).Formula("XMATCH(25,A1:A4,2)");
                sheet.Cell(10, 5).Formula("MATCH(25,A1:B4,1)");

                ExcelFormulaInspection before = sheet.InspectFormulas();
                Assert.Equal(10, before.TotalFormulas);
                Assert.Equal(10, before.SupportedFormulas);
                Assert.Contains("MATCH", before.Capabilities.SupportedFunctions);
                Assert.Contains("XMATCH", before.Capabilities.SupportedFunctions);
                Assert.Contains("XLOOKUP", before.Capabilities.SupportedFunctions);
                Assert.All(before.Formulas, formula => Assert.True(formula.IsSupportedByOfficeIMO));

                Assert.Equal(10, document.Calculate());
                ExcelFormulaInspection after = document.InspectFormulas();
                Assert.Contains(after.Formulas, formula => formula.CellReference == "E1" && formula.CachedValue == "2");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "E2" && formula.CachedValue == "2");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "E3" && formula.CachedValue == "3");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "E4" && formula.CachedValue == "3");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "E5" && formula.CachedValue == "2");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "E6" && formula.CachedValue == "3");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "E7" && formula.CachedValue == "Mid");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "E8" && formula.CachedValue == "High");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "E9" && formula.CachedValue == "#N/A");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "E10" && formula.CachedValue == "#N/A");
                document.Save();
            }

            using (ExcelDocument document = ExcelDocument.Load(filePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                Assert.Empty(document.ValidateDocument());
            }
        }

        [Fact]
        public void Test_FormulaEvaluator_CalculatesConditionalAggregatesWithCriteriaCells() {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelFormulaEvaluator.ConditionalAggregates.xlsx");

            using (ExcelDocument document = ExcelDocument.Create(filePath)) {
                ExcelSheet sheet = document.AddSheet("Sales");
                sheet.Cell(1, 1).Value("Region");
                sheet.Cell(1, 2).Value("Quarter");
                sheet.Cell(1, 3).Value("Amount");
                sheet.Cell(2, 1).Value("East");
                sheet.Cell(2, 2).Value("Q1");
                sheet.Cell(2, 3).Value(10d);
                sheet.Cell(3, 1).Value("West");
                sheet.Cell(3, 2).Value("Q1");
                sheet.Cell(3, 3).Value(15d);
                sheet.Cell(4, 1).Value("East");
                sheet.Cell(4, 2).Value("Q2");
                sheet.Cell(4, 3).Value(20d);
                sheet.Cell(5, 1).Value("East");
                sheet.Cell(5, 2).Value("Q1");
                sheet.Cell(5, 3).Value(30d);

                sheet.Cell(1, 5).Value("East");
                sheet.Cell(2, 5).Value("Q1");
                sheet.Cell(3, 5).Value(">15");

                sheet.Cell(1, 6).Formula("COUNTIF(A2:A5,E1)");
                sheet.Cell(2, 6).Formula("SUMIF(A2:A5,E1,C2:C5)");
                sheet.Cell(3, 6).Formula("AVERAGEIF(A2:A5,E1,C2:C5)");
                sheet.Cell(4, 6).Formula("COUNTIFS(A2:A5,E1,B2:B5,E2)");
                sheet.Cell(5, 6).Formula("SUMIFS(C2:C5,A2:A5,E1,B2:B5,E2)");
                sheet.Cell(6, 6).Formula("AVERAGEIFS(C2:C5,A2:A5,E1,B2:B5,E2)");
                sheet.Cell(7, 6).Formula("SUMIFS(C2:C5,A2:A5,E1,C2:C5,E3)");
                sheet.Cell(8, 6).Formula("COUNTIF(A2:A5,\"E*\")");
                sheet.Cell(9, 6).Formula("MINIFS(C2:C5,A2:A5,E1,B2:B5,E2)");
                sheet.Cell(10, 6).Formula("MAXIFS(C2:C5,A2:A5,E1,B2:B5,E2)");
                sheet.Cell(11, 6).Formula("MINIFS(C2:C5,A2:A5,\"North\")");

                ExcelFormulaInspection before = sheet.InspectFormulas();
                Assert.Equal(11, before.TotalFormulas);
                Assert.Equal(11, before.SupportedFormulas);
                Assert.Contains("SUMIFS", before.Capabilities.SupportedFunctions);
                Assert.Contains("AVERAGEIFS", before.Capabilities.SupportedFunctions);
                Assert.Contains("MINIFS", before.Capabilities.SupportedFunctions);
                Assert.Contains("MAXIFS", before.Capabilities.SupportedFunctions);
                Assert.Contains(before.Formulas, formula => formula.CellReference == "F11" && formula.IsSupportedByOfficeIMO);

                Assert.Equal(11, document.Calculate());
                ExcelFormulaInspection after = document.InspectFormulas();
                Assert.Contains(after.Formulas, formula => formula.CellReference == "F1" && formula.CachedValue == "3");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "F2" && formula.CachedValue == "60");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "F3" && formula.CachedValue == "20");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "F4" && formula.CachedValue == "2");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "F5" && formula.CachedValue == "40");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "F6" && formula.CachedValue == "20");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "F7" && formula.CachedValue == "50");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "F8" && formula.CachedValue == "3");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "F9" && formula.CachedValue == "10");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "F10" && formula.CachedValue == "30");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "F11" && formula.CachedValue == "0");
                document.Save();
            }

            using (ExcelDocument document = ExcelDocument.Load(filePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                Assert.Empty(document.ValidateDocument());
            }
        }

        [Fact]
        public void Test_FormulaEvaluator_CalculatesXLookupFallbackAndSearchMode() {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelFormulaEvaluator.XLookupFallback.xlsx");

            using (ExcelDocument document = ExcelDocument.Create(filePath)) {
                ExcelSheet sheet = document.AddSheet("Sales");
                sheet.Cell(1, 1).Value("Region");
                sheet.Cell(1, 2).Value("Amount");
                sheet.Cell(1, 3).Value("Owner");
                sheet.Cell(2, 1).Value("East");
                sheet.Cell(2, 2).Value(10d);
                sheet.Cell(2, 3).Value("Alice");
                sheet.Cell(3, 1).Value("West");
                sheet.Cell(3, 2).Value(20d);
                sheet.Cell(3, 3).Value("Bob");
                sheet.Cell(4, 1).Value("East");
                sheet.Cell(4, 2).Value(30d);
                sheet.Cell(4, 3).Value("Ann");

                sheet.Cell(1, 5).Formula("XLOOKUP(\"West\",A2:A4,B2:B4,\"Missing\",0)");
                sheet.Cell(2, 5).Formula("XLOOKUP(\"North\",A2:A4,C2:C4,\"Missing\",0)");
                sheet.Cell(3, 5).Formula("XLOOKUP(\"East\",A2:A4,C2:C4,\"Missing\",0,-1)");
                sheet.Cell(4, 5).Formula("XLOOKUP(\"North\",A2:A4,B2:B4,0,0)");

                ExcelFormulaInspection before = sheet.InspectFormulas();
                Assert.Equal(4, before.TotalFormulas);
                Assert.Equal(4, before.SupportedFormulas);

                Assert.Equal(4, document.Calculate());
                ExcelFormulaInspection after = document.InspectFormulas();
                Assert.Contains(after.Formulas, formula => formula.CellReference == "E1" && formula.CachedValue == "20");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "E2" && formula.CachedValue == "Missing");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "E3" && formula.CachedValue == "Ann");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "E4" && formula.CachedValue == "0");
                document.Save();
            }

            using (ExcelDocument document = ExcelDocument.Load(filePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                Assert.Empty(document.ValidateDocument());
            }
        }

        [Fact]
        public void Test_FormulaEvaluator_CalculatesValueReturningIfAndIfError() {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelFormulaEvaluator.IfTextResults.xlsx");

            using (ExcelDocument document = ExcelDocument.Create(filePath)) {
                ExcelSheet sheet = document.AddSheet("Sales");
                sheet.Cell(1, 1).Value("Region");
                sheet.Cell(1, 2).Value("Amount");
                sheet.Cell(1, 3).Value("Owner");
                sheet.Cell(2, 1).Value("East");
                sheet.Cell(2, 2).Value(10d);
                sheet.Cell(2, 3).Value("Alice");
                sheet.Cell(3, 1).Value("West");
                sheet.Cell(3, 2).Value(20d);
                sheet.Cell(3, 3).Value("Bob");
                sheet.Cell(4, 1).Value("East");
                sheet.Cell(4, 2).Value(30d);
                sheet.Cell(4, 3).Value("Ann");

                sheet.Cell(1, 5).Formula("IF(A2=\"East\",\"Priority\",\"Standard\")");
                sheet.Cell(2, 5).Formula("IF(A3<>\"East\",\"Other\",\"Priority\")");
                sheet.Cell(3, 5).Formula("IF(B2>15,\"High\",\"Low\")");
                sheet.Cell(4, 5).Formula("IFERROR(XLOOKUP(\"North\",A2:A4,C2:C4),\"Missing\")");
                sheet.Cell(5, 5).Formula("IFERROR(XLOOKUP(\"West\",A2:A4,C2:C4),\"Missing\")");
                sheet.Cell(6, 5).Formula("IF(A2=A4,\"Same\",\"Different\")");

                ExcelFormulaInspection before = sheet.InspectFormulas();
                Assert.Equal(6, before.TotalFormulas);
                Assert.Equal(6, before.SupportedFormulas);

                Assert.Equal(6, document.Calculate());
                ExcelFormulaInspection after = document.InspectFormulas();
                Assert.Contains(after.Formulas, formula => formula.CellReference == "E1" && formula.CachedValue == "Priority");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "E2" && formula.CachedValue == "Other");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "E3" && formula.CachedValue == "Low");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "E4" && formula.CachedValue == "Missing");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "E5" && formula.CachedValue == "Bob");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "E6" && formula.CachedValue == "Same");
                document.Save();
            }

            using (ExcelDocument document = ExcelDocument.Load(filePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                Assert.Empty(document.ValidateDocument());
            }
        }

        [Fact]
        public void Test_FormulaEvaluator_CalculatesTextFormattingFunction() {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelFormulaEvaluator.TextFunction.xlsx");

            using (ExcelDocument document = ExcelDocument.Create(filePath)) {
                ExcelSheet sheet = document.AddSheet("Summary");
                sheet.Cell(1, 1).Value("East");
                sheet.Cell(1, 2).Value(1234.5d);
                sheet.Cell(1, 3).Value(0.257d);

                sheet.Cell(1, 5).Formula("TEXT(B1,\"#,##0.00\")");
                sheet.Cell(2, 5).Formula("TEXT(C1,\"0.0%\")");
                sheet.Cell(3, 5).Formula("TEXT(DATE(2026,5,28),\"yyyy-mm-dd\")");
                sheet.Cell(4, 5).Formula("TEXT(DATE(2026,5,28),\"mmm yyyy\")");
                sheet.Cell(5, 5).Formula("TEXT(TIME(9,5,0),\"hh:mm\")");
                sheet.Cell(6, 5).Formula("TEXT(A1,\"@\")");

                ExcelFormulaInspection before = sheet.InspectFormulas();
                Assert.Equal(6, before.TotalFormulas);
                Assert.Equal(6, before.SupportedFormulas);
                Assert.Contains("TEXT", before.Capabilities.SupportedFunctions);

                Assert.Equal(6, document.Calculate());
                ExcelFormulaInspection after = document.InspectFormulas();
                Assert.Contains(after.Formulas, formula => formula.CellReference == "E1" && formula.CachedValue == "1,234.50");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "E2" && formula.CachedValue == "25.7%");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "E3" && formula.CachedValue == "2026-05-28");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "E4" && formula.CachedValue == "May 2026");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "E5" && formula.CachedValue == "09:05");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "E6" && formula.CachedValue == "East");
                document.Save();
            }

            using (ExcelDocument document = ExcelDocument.Load(filePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                Assert.Empty(document.ValidateDocument());
            }
        }

        [Fact]
        public void Test_FormulaEvaluator_CalculatesTextCaseReportLabels() {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelFormulaEvaluator.TextCaseFunctions.xlsx");

            using (ExcelDocument document = ExcelDocument.Create(filePath)) {
                ExcelSheet sheet = document.AddSheet("Labels");
                sheet.Cell(1, 1).Value("north region");
                sheet.Cell(2, 1).Value("Q1-sales review");
                sheet.Cell(3, 1).Value("  MIXED   spacing  ");

                sheet.Cell(1, 3).Formula("UPPER(A1)");
                sheet.Cell(2, 3).Formula("LOWER(\"READY\")");
                sheet.Cell(3, 3).Formula("PROPER(A2)");
                sheet.Cell(4, 3).Formula("PROPER(TRIM(A3))");
                sheet.Cell(5, 3).Formula("CONCAT(UPPER(LEFT(A1,1)),RIGHT(A1,5))");
                sheet.Cell(6, 3).Formula("PROPER(A1,A2)");

                ExcelFormulaInspection before = sheet.InspectFormulas();
                Assert.Equal(6, before.TotalFormulas);
                Assert.Equal(5, before.SupportedFormulas);
                Assert.Contains("UPPER", before.Capabilities.SupportedFunctions);
                Assert.Contains("LOWER", before.Capabilities.SupportedFunctions);
                Assert.Contains("PROPER", before.Capabilities.SupportedFunctions);
                Assert.Contains(before.Formulas, formula => formula.CellReference == "C6" && !formula.IsSupportedByOfficeIMO);

                Assert.Equal(5, document.Calculate());
                ExcelFormulaInspection after = document.InspectFormulas();
                Assert.Contains(after.Formulas, formula => formula.CellReference == "C1" && formula.CachedValue == "NORTH REGION");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "C2" && formula.CachedValue == "ready");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "C3" && formula.CachedValue == "Q1-Sales Review");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "C4" && formula.CachedValue == "Mixed Spacing");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "C5" && formula.CachedValue == "Negion");
                document.Save();
            }

            using (ExcelDocument document = ExcelDocument.Load(filePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                Assert.Empty(document.ValidateDocument());
            }
        }

        [Fact]
        public void Test_FormulaEvaluator_CalculatesTextCleanupReportFunctions() {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelFormulaEvaluator.TextCleanupFunctions.xlsx");

            using (ExcelDocument document = ExcelDocument.Create(filePath)) {
                ExcelSheet sheet = document.AddSheet("Labels");
                sheet.Cell(1, 1).Value("North - Q1 - Draft");
                sheet.Cell(2, 1).Value("1,234.50");
                sheet.Cell(3, 1).Value("west region");

                sheet.Cell(1, 3).Formula("SUBSTITUTE(A1,\" - \",\" / \")");
                sheet.Cell(2, 3).Formula("SUBSTITUTE(A1,\" - \",\" | \",2)");
                sheet.Cell(3, 3).Formula("FIND(\"Q1\",A1)");
                sheet.Cell(4, 3).Formula("SEARCH(\"REGION\",A3)");
                sheet.Cell(5, 3).Formula("VALUE(A2)");
                sheet.Cell(6, 3).Formula("CONCATENATE(LEFT(A3,4),\":\",VALUE(\"42\"))");
                sheet.Cell(7, 3).Formula("VALUE(SUBSTITUTE(\"$1,234\",\"$\",\"\"))");

                ExcelFormulaInspection before = sheet.InspectFormulas();
                Assert.Equal(7, before.TotalFormulas);
                Assert.Equal(7, before.SupportedFormulas);
                Assert.Contains("SUBSTITUTE", before.Capabilities.SupportedFunctions);
                Assert.Contains("FIND", before.Capabilities.SupportedFunctions);
                Assert.Contains("SEARCH", before.Capabilities.SupportedFunctions);
                Assert.Contains("VALUE", before.Capabilities.SupportedFunctions);
                Assert.Contains("CONCATENATE", before.Capabilities.SupportedFunctions);

                Assert.Equal(7, document.Calculate());
                ExcelFormulaInspection after = document.InspectFormulas();
                Assert.Contains(after.Formulas, formula => formula.CellReference == "C1" && formula.CachedValue == "North / Q1 / Draft");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "C2" && formula.CachedValue == "North - Q1 | Draft");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "C3" && formula.CachedValue == "9");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "C4" && formula.CachedValue == "6");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "C5" && formula.CachedValue == "1234.5");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "C6" && formula.CachedValue == "west:42");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "C7" && formula.CachedValue == "1234");
                document.Save();
            }

            using (ExcelDocument document = ExcelDocument.Load(filePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                Assert.Empty(document.ValidateDocument());
            }
        }

        [Fact]
        public void Test_FormulaEvaluator_CalculatesTextBeforeAfterReportFunctions() {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelFormulaEvaluator.TextBeforeAfterFunctions.xlsx");

            using (ExcelDocument document = ExcelDocument.Create(filePath)) {
                ExcelSheet sheet = document.AddSheet("Labels");
                sheet.Cell(1, 1).Value("North - Q1 - Draft");
                sheet.Cell(2, 1).Value("Region=West|Status=Open");
                sheet.Cell(3, 1).Value("alpha-BETA-gamma");

                sheet.Cell(1, 3).Formula("TEXTBEFORE(A1,\" - \")");
                sheet.Cell(2, 3).Formula("TEXTAFTER(A1,\" - \")");
                sheet.Cell(3, 3).Formula("TEXTBEFORE(A1,\" - \",2)");
                sheet.Cell(4, 3).Formula("TEXTAFTER(A1,\" - \",2)");
                sheet.Cell(5, 3).Formula("TEXTBEFORE(A1,\" - \",-1)");
                sheet.Cell(6, 3).Formula("TEXTAFTER(A1,\" - \",-1)");
                sheet.Cell(7, 3).Formula("TEXTBEFORE(A3,\"beta\",1,1)");
                sheet.Cell(8, 3).Formula("TEXTAFTER(A3,\"beta\",1,1)");
                sheet.Cell(9, 3).Formula("TEXTBEFORE(A2,\";\",1,0,FALSE,\"Missing\")");
                sheet.Cell(10, 3).Formula("TEXTBEFORE(A2,\";\",1,0,TRUE)");
                sheet.Cell(11, 3).Formula("TEXTAFTER(A2,\";\",1,0,FALSE,\"Missing\")");
                sheet.Cell(12, 3).Formula("TEXTBEFORE(A1,\"\")");
                sheet.Cell(13, 3).Formula("TEXTAFTER(A1,\" - \",0)");

                ExcelFormulaInspection before = sheet.InspectFormulas();
                Assert.Equal(13, before.TotalFormulas);
                Assert.Equal(11, before.SupportedFormulas);
                Assert.Contains("TEXTBEFORE", before.Capabilities.SupportedFunctions);
                Assert.Contains("TEXTAFTER", before.Capabilities.SupportedFunctions);
                Assert.Contains(before.Formulas, formula => formula.CellReference == "C12" && !formula.IsSupportedByOfficeIMO);
                Assert.Contains(before.Formulas, formula => formula.CellReference == "C13" && !formula.IsSupportedByOfficeIMO);

                Assert.Equal(11, document.Calculate());
                ExcelFormulaInspection after = document.InspectFormulas();
                Assert.Contains(after.Formulas, formula => formula.CellReference == "C1" && formula.CachedValue == "North");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "C2" && formula.CachedValue == "Q1 - Draft");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "C3" && formula.CachedValue == "North - Q1");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "C4" && formula.CachedValue == "Draft");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "C5" && formula.CachedValue == "North - Q1");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "C6" && formula.CachedValue == "Draft");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "C7" && formula.CachedValue == "alpha-");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "C8" && formula.CachedValue == "-gamma");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "C9" && formula.CachedValue == "Missing");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "C10" && formula.CachedValue == "Region=West|Status=Open");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "C11" && formula.CachedValue == "Missing");
                document.Save();
            }

            using (ExcelDocument document = ExcelDocument.Load(filePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                Assert.Empty(document.ValidateDocument());
            }
        }

        [Fact]
        public void Test_FormulaEvaluator_CalculatesTextJoinExactReptAndSumProductReportFunctions() {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelFormulaEvaluator.TextJoinExactReptSumProduct.xlsx");

            using (ExcelDocument document = ExcelDocument.Create(filePath)) {
                ExcelSheet sheet = document.AddSheet("Report");
                sheet.Cell(1, 1).Value(1d);
                sheet.Cell(2, 1).Value(2d);
                sheet.Cell(3, 1).Value(3d);
                sheet.Cell(1, 2).Value(10d);
                sheet.Cell(2, 2).Value(20d);
                sheet.Cell(3, 2).Value(30d);
                sheet.Cell(1, 3).Value("North");
                sheet.Cell(2, 3).Value(string.Empty);
                sheet.Cell(3, 3).Value("West");
                sheet.Cell(4, 3).Value("East");

                sheet.Cell(1, 5).Formula("TEXTJOIN(\"/\",TRUE,C1:C4)");
                sheet.Cell(2, 5).Formula("TEXTJOIN(\"-\",FALSE,C1:C3)");
                sheet.Cell(3, 5).Formula("EXACT(C1,\"North\")");
                sheet.Cell(4, 5).Formula("EXACT(C1,\"north\")");
                sheet.Cell(5, 5).Formula("REPT(\"*\",3)");
                sheet.Cell(6, 5).Formula("CONCAT(REPT(\"0\",2),TEXT(A1,\"0\"))");
                sheet.Cell(7, 5).Formula("SUMPRODUCT(A1:A3,B1:B3)");
                sheet.Cell(8, 5).Formula("SUMPRODUCT(A1:A3)");
                sheet.Cell(9, 5).Formula("SUMPRODUCT(A1:A3,B1:B2)");
                sheet.Cell(10, 5).Formula("REPT(\"x\",-1)");

                ExcelFormulaInspection before = sheet.InspectFormulas();
                Assert.Equal(10, before.TotalFormulas);
                Assert.Equal(10, before.SupportedFormulas);
                Assert.Contains("TEXTJOIN", before.Capabilities.SupportedFunctions);
                Assert.Contains("EXACT", before.Capabilities.SupportedFunctions);
                Assert.Contains("REPT", before.Capabilities.SupportedFunctions);
                Assert.Contains("SUMPRODUCT", before.Capabilities.SupportedFunctions);
                Assert.Contains(before.Formulas, formula => formula.CellReference == "E9" && formula.IsSupportedByOfficeIMO);
                Assert.Contains(before.Formulas, formula => formula.CellReference == "E10" && formula.IsSupportedByOfficeIMO);

                Assert.Equal(10, document.Calculate());
                ExcelFormulaInspection after = document.InspectFormulas();
                Assert.Contains(after.Formulas, formula => formula.CellReference == "E1" && formula.CachedValue == "North/West/East");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "E2" && formula.CachedValue == "North--West");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "E3" && formula.CachedValue == "1");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "E4" && formula.CachedValue == "0");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "E5" && formula.CachedValue == "***");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "E6" && formula.CachedValue == "001");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "E7" && formula.CachedValue == "140");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "E8" && formula.CachedValue == "6");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "E9" && formula.CachedValue == "#VALUE!");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "E10" && formula.CachedValue == "#VALUE!");
                document.Save();
            }

            using (ExcelDocument document = ExcelDocument.Load(filePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                Assert.Empty(document.ValidateDocument());
            }
        }

        [Fact]
        public void Test_FormulaEvaluator_CalculatesDateAndTimeReportFunctions() {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelFormulaEvaluator.DateTimeReportFunctions.xlsx");

            using (ExcelDocument document = ExcelDocument.Create(filePath)) {
                ExcelSheet sheet = document.AddSheet("Schedule");
                sheet.Cell(1, 1).Value(new DateTime(2026, 5, 28, 9, 5, 7));
                sheet.Cell(1, 2).Value(new DateTime(2026, 5, 27));

                sheet.Cell(1, 4).Formula("YEAR(A1)");
                sheet.Cell(2, 4).Formula("MONTH(A1)");
                sheet.Cell(3, 4).Formula("DAY(A1)");
                sheet.Cell(4, 4).Formula("HOUR(A1)");
                sheet.Cell(5, 4).Formula("MINUTE(A1)");
                sheet.Cell(6, 4).Formula("SECOND(A1)");
                sheet.Cell(7, 4).Formula("TEXT(EDATE(A1,1),\"yyyy-mm-dd\")");
                sheet.Cell(8, 4).Formula("TEXT(EOMONTH(A1,0),\"yyyy-mm-dd\")");
                sheet.Cell(9, 4).Formula("DAYS(DATE(2026,6,11),DATE(2026,5,28))");
                sheet.Cell(10, 4).Formula("WEEKDAY(DATE(2026,5,31),2)");
                sheet.Cell(11, 4).Formula("NETWORKDAYS(DATE(2026,5,25),DATE(2026,5,29),B1:B1)");
                sheet.Cell(12, 4).Formula("TEXT(TIME(23,75,0),\"hh:mm\")");
                sheet.Cell(13, 4).Formula("TEXT(DATEVALUE(\"2026-05-28\"),\"yyyy-mm-dd\")");
                sheet.Cell(14, 4).Formula("YEAR(DATEVALUE(\"May 28 2026\"))");
                sheet.Cell(15, 4).Formula("TEXT(DATEVALUE(\"5/28/2026\"),\"yyyy-mm-dd\")");
                sheet.Cell(16, 4).Formula("TEXT(TIMEVALUE(\"09:05:07\"),\"hh:mm\")");
                sheet.Cell(17, 4).Formula("SECOND(TIMEVALUE(\"09:05:07\"))");
                sheet.Cell(18, 4).Formula("TEXT(DATEVALUE(TEXT(A1,\"yyyy-mm-dd\")),\"yyyy-mm-dd\")");
                sheet.Cell(19, 4).Formula("DATEVALUE(\"not a date\")");
                sheet.Cell(20, 4).Formula("DATEVALUE(\"2026-05-28\")");
                sheet.Cell(21, 4).Formula("TIMEVALUE(\"09:05:07\")");
                sheet.Cell(22, 4).Formula("WEEKNUM(A1)");
                sheet.Cell(23, 4).Formula("WEEKNUM(A1,2)");
                sheet.Cell(24, 4).Formula("ISOWEEKNUM(DATE(2021,1,1))");
                sheet.Cell(25, 4).Formula("WEEKNUM(DATE(2021,1,1),21)");
                sheet.Cell(26, 4).Formula("DAYS360(DATE(2026,2,28),DATE(2026,3,31))");
                sheet.Cell(27, 4).Formula("DAYS360(DATE(2026,2,28),DATE(2026,3,31),TRUE)");

                ExcelFormulaInspection before = sheet.InspectFormulas();
                Assert.Equal(27, before.TotalFormulas);
                Assert.Equal(26, before.SupportedFormulas);
                Assert.Contains("EDATE", before.Capabilities.SupportedFunctions);
                Assert.Contains("EOMONTH", before.Capabilities.SupportedFunctions);
                Assert.Contains("NETWORKDAYS", before.Capabilities.SupportedFunctions);
                Assert.Contains("DATEVALUE", before.Capabilities.SupportedFunctions);
                Assert.Contains("TIMEVALUE", before.Capabilities.SupportedFunctions);
                Assert.Contains("WEEKNUM", before.Capabilities.SupportedFunctions);
                Assert.Contains("ISOWEEKNUM", before.Capabilities.SupportedFunctions);
                Assert.Contains("DAYS360", before.Capabilities.SupportedFunctions);
                Assert.Contains(before.Formulas, formula => formula.CellReference == "D19" && !formula.IsSupportedByOfficeIMO);

                Assert.Equal(26, document.Calculate());
                ExcelFormulaInspection after = document.InspectFormulas();
                Assert.Contains(after.Formulas, formula => formula.CellReference == "D1" && formula.CachedValue == "2026");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "D2" && formula.CachedValue == "5");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "D3" && formula.CachedValue == "28");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "D4" && formula.CachedValue == "9");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "D5" && formula.CachedValue == "5");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "D6" && formula.CachedValue == "7");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "D7" && formula.CachedValue == "2026-06-28");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "D8" && formula.CachedValue == "2026-05-31");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "D9" && formula.CachedValue == "14");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "D10" && formula.CachedValue == "7");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "D11" && formula.CachedValue == "4");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "D12" && formula.CachedValue == "00:15");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "D13" && formula.CachedValue == "2026-05-28");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "D14" && formula.CachedValue == "2026");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "D15" && formula.CachedValue == "2026-05-28");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "D16" && formula.CachedValue == "09:05");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "D17" && formula.CachedValue == "7");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "D18" && formula.CachedValue == "2026-05-28");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "D19" && string.IsNullOrEmpty(formula.CachedValue));
                AssertCachedNumber(after, "D20", new DateTime(2026, 5, 28).ToOADate());
                AssertCachedNumber(after, "D21", new TimeSpan(9, 5, 7).TotalDays);
                Assert.Contains(after.Formulas, formula => formula.CellReference == "D22" && formula.CachedValue == "22");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "D23" && formula.CachedValue == "22");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "D24" && formula.CachedValue == "53");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "D25" && formula.CachedValue == "53");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "D26" && formula.CachedValue == "30");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "D27" && formula.CachedValue == "32");
                document.Save();
            }

            using (ExcelDocument document = ExcelDocument.Load(filePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                Assert.Empty(document.ValidateDocument());
            }
        }

        [Fact]
        public void Test_FormulaEvaluator_CalculatesDateDifReportUnits() {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelFormulaEvaluator.DateDifFunctions.xlsx");

            using (ExcelDocument document = ExcelDocument.Create(filePath)) {
                ExcelSheet sheet = document.AddSheet("Schedule");
                sheet.Cell(1, 1).Value(new DateTime(2020, 1, 15));
                sheet.Cell(1, 2).Value(new DateTime(2026, 5, 28));

                sheet.Cell(1, 4).Formula("DATEDIF(A1,B1,\"Y\")");
                sheet.Cell(2, 4).Formula("DATEDIF(A1,B1,\"M\")");
                sheet.Cell(3, 4).Formula("DATEDIF(A1,B1,\"D\")");
                sheet.Cell(4, 4).Formula("DATEDIF(A1,B1,\"YM\")");
                sheet.Cell(5, 4).Formula("DATEDIF(A1,B1,\"YD\")");
                sheet.Cell(6, 4).Formula("DATEDIF(A1,B1,\"MD\")");
                sheet.Cell(7, 4).Formula("DATEDIF(B1,A1,\"D\")");

                ExcelFormulaInspection before = sheet.InspectFormulas();
                Assert.Equal(7, before.TotalFormulas);
                Assert.Equal(7, before.SupportedFormulas);
                Assert.Contains("DATEDIF", before.Capabilities.SupportedFunctions);

                Assert.Equal(7, document.Calculate());
                ExcelFormulaInspection after = document.InspectFormulas();
                Assert.Contains(after.Formulas, formula => formula.CellReference == "D1" && formula.CachedValue == "6");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "D2" && formula.CachedValue == "76");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "D3" && formula.CachedValue == "2325");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "D4" && formula.CachedValue == "4");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "D5" && formula.CachedValue == "133");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "D6" && formula.CachedValue == "13");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "D7" && formula.CachedValue == "#NUM!");
                document.Save();
            }

            using (ExcelDocument document = ExcelDocument.Load(filePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                Assert.Empty(document.ValidateDocument());
            }
        }

        [Fact]
        public void Test_FormulaEvaluator_CalculatesYearFracReportBases() {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelFormulaEvaluator.YearFracFunctions.xlsx");

            using (ExcelDocument document = ExcelDocument.Create(filePath)) {
                ExcelSheet sheet = document.AddSheet("Schedule");
                sheet.Cell(1, 1).Value(new DateTime(2024, 1, 1));
                sheet.Cell(1, 2).Value(new DateTime(2025, 1, 1));
                sheet.Cell(2, 1).Value(new DateTime(2024, 1, 31));
                sheet.Cell(2, 2).Value(new DateTime(2024, 2, 29));

                sheet.Cell(1, 4).Formula("YEARFRAC(A1,B1)");
                sheet.Cell(2, 4).Formula("YEARFRAC(A1,B1,1)");
                sheet.Cell(3, 4).Formula("YEARFRAC(A1,B1,2)");
                sheet.Cell(4, 4).Formula("YEARFRAC(A1,B1,3)");
                sheet.Cell(5, 4).Formula("YEARFRAC(A2,B2,0)");
                sheet.Cell(6, 4).Formula("YEARFRAC(A2,B2,4)");
                sheet.Cell(7, 4).Formula("YEARFRAC(B1,A1,1)");
                sheet.Cell(8, 4).Formula("YEARFRAC(A1,B1,5)");

                ExcelFormulaInspection before = sheet.InspectFormulas();
                Assert.Equal(8, before.TotalFormulas);
                Assert.Equal(7, before.SupportedFormulas);
                Assert.Contains("YEARFRAC", before.Capabilities.SupportedFunctions);
                Assert.Contains(before.Formulas, formula => formula.CellReference == "D8" && !formula.IsSupportedByOfficeIMO);

                Assert.Equal(7, document.Calculate());
                ExcelFormulaInspection after = document.InspectFormulas();
                AssertCachedNumber(after, "D1", 1d);
                AssertCachedNumber(after, "D2", 1d);
                AssertCachedNumber(after, "D3", 366d / 360d);
                AssertCachedNumber(after, "D4", 366d / 365d);
                AssertCachedNumber(after, "D5", 29d / 360d);
                AssertCachedNumber(after, "D6", 29d / 360d);
                AssertCachedNumber(after, "D7", 1d);
                document.Save();
            }

            using (ExcelDocument document = ExcelDocument.Load(filePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                Assert.Empty(document.ValidateDocument());
            }
        }

        [Fact]
        public void Test_FormulaEvaluator_CalculatesFinancialReportFunctions() {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelFormulaEvaluator.FinancialFunctions.xlsx");

            using (ExcelDocument document = ExcelDocument.Create(filePath)) {
                ExcelSheet sheet = document.AddSheet("Finance");
                sheet.Cell(1, 1).Value(0.05d / 12d);
                sheet.Cell(2, 1).Value(360d);
                sheet.Cell(3, 1).Value(250000d);
                sheet.Cell(6, 1).Value(100d);
                sheet.Cell(7, 1).Value(200d);
                sheet.Cell(8, 1).Value(300d);

                sheet.Cell(1, 4).Formula("PMT(A1,A2,A3)");
                sheet.Cell(2, 4).Formula("PV(A1,A2,PMT(A1,A2,A3))");
                sheet.Cell(3, 4).Formula("FV(A1,60,-200,0)");
                sheet.Cell(4, 4).Formula("NPER(A1,PMT(A1,A2,A3),A3)");
                sheet.Cell(5, 4).Formula("NPV(0.1,A6:A8)");
                sheet.Cell(6, 4).Formula("PMT(0,12,1200)");
                sheet.Cell(7, 4).Formula("PV(0,12,-100)");
                sheet.Cell(8, 4).Formula("FV(0,12,-100)");
                sheet.Cell(9, 4).Formula("PMT(A1,A2,A3,0,1)");
                sheet.Cell(10, 4).Formula("PMT(A1,A2,A3,0,2)");
                sheet.Cell(11, 4).Formula("NPER(A1,0,A3)");

                ExcelFormulaInspection before = sheet.InspectFormulas();
                Assert.Equal(11, before.TotalFormulas);
                Assert.Equal(10, before.SupportedFormulas);
                Assert.Contains("PMT", before.Capabilities.SupportedFunctions);
                Assert.Contains("PV", before.Capabilities.SupportedFunctions);
                Assert.Contains("FV", before.Capabilities.SupportedFunctions);
                Assert.Contains("NPER", before.Capabilities.SupportedFunctions);
                Assert.Contains("NPV", before.Capabilities.SupportedFunctions);
                Assert.Contains(before.Formulas, formula => formula.CellReference == "D10" && formula.IsSupportedByOfficeIMO);
                Assert.Contains(before.Formulas, formula => formula.CellReference == "D11" && !formula.IsSupportedByOfficeIMO);

                Assert.Equal(10, document.Calculate());
                ExcelFormulaInspection after = document.InspectFormulas();
                AssertCachedNumber(after, "D1", -1342.05405753035d, precision: 8);
                AssertCachedNumber(after, "D2", 250000d, precision: 8);
                AssertCachedNumber(after, "D3", 13601.2165681686d, precision: 8);
                AssertCachedNumber(after, "D4", 360d, precision: 8);
                AssertCachedNumber(after, "D5", 481.592787377911d, precision: 8);
                AssertCachedNumber(after, "D6", -100d);
                AssertCachedNumber(after, "D7", 1200d);
                AssertCachedNumber(after, "D8", 1200d);
                AssertCachedNumber(after, "D9", -1336.48536849495d, precision: 8);
                AssertCachedNumber(after, "D10", -1336.48536849495d, precision: 8);
                document.Save();
            }

            using (ExcelDocument document = ExcelDocument.Load(filePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                Assert.Empty(document.ValidateDocument());
            }
        }

        [Fact]
        public void Test_FormulaEvaluator_RejectsOversizedCovarianceRanges() {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelFormulaEvaluator.OversizedCovarianceRange.xlsx");

            using (ExcelDocument document = ExcelDocument.Create(filePath)) {
                ExcelSheet sheet = document.AddSheet("Stats");
                document.AddSheet("Data");
                sheet.Cell(1, 1).Formula("COVARIANCE.P(Data!A1:XFD1048576,Data!A1:XFD1048576)");

                ExcelFormulaInspection inspection = sheet.InspectFormulas();
                Assert.Equal(1, inspection.TotalFormulas);
                Assert.Equal(0, inspection.SupportedFormulas);
                Assert.Contains(inspection.Formulas, formula => formula.CellReference == "A1" && !formula.IsSupportedByOfficeIMO);
                Assert.Equal(0, document.Calculate());
                document.Save();
            }

            using (ExcelDocument document = ExcelDocument.Load(filePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                Assert.Empty(document.ValidateDocument());
            }
        }

        [Fact]
        public void Test_FormulaEvaluator_RejectsCumulativeOversizedFormulaRanges() {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelFormulaEvaluator.CumulativeOversizedRanges.xlsx");

            using (ExcelDocument document = ExcelDocument.Create(filePath)) {
                ExcelSheet sheet = document.AddSheet("Stats");
                document.AddSheet("Data");
                sheet.Cell(1, 1).Formula("COVARIANCE.P(Data!A1:A100000,Data!B1:B100000)");

                ExcelFormulaInspection inspection = sheet.InspectFormulas();
                Assert.Equal(1, inspection.TotalFormulas);
                Assert.Equal(0, inspection.SupportedFormulas);
                Assert.Contains(inspection.Formulas, formula => formula.CellReference == "A1" && !formula.IsSupportedByOfficeIMO);
                Assert.Equal(0, document.Calculate());
                document.Save();
            }

            using (ExcelDocument document = ExcelDocument.Load(filePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                Assert.Empty(document.ValidateDocument());
            }
        }

        [Fact]
        public void Test_FormulaEvaluator_RejectsOversizedDirectLookupRange() {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelFormulaEvaluator.OversizedLookupRange.xlsx");

            using (ExcelDocument document = ExcelDocument.Create(filePath)) {
                ExcelSheet sheet = document.AddSheet("Lookup");
                document.AddSheet("Data");
                sheet.Cell(1, 1).Formula("VLOOKUP(\"missing\",Data!A1:A100001,1,FALSE)");

                ExcelFormulaInspection inspection = sheet.InspectFormulas();
                Assert.Equal(1, inspection.TotalFormulas);
                Assert.Equal(0, inspection.SupportedFormulas);
                Assert.Contains(inspection.Formulas, formula => formula.CellReference == "A1" && !formula.IsSupportedByOfficeIMO);
                Assert.Equal(0, document.Calculate());
                document.Save();
            }

            using (ExcelDocument document = ExcelDocument.Load(filePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                Assert.Empty(document.ValidateDocument());
            }
        }

        [Fact]
        public void Test_FormulaEvaluator_CalculatesStatisticalReportFunctions() {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelFormulaEvaluator.StatisticalFunctions.xlsx");

            using (ExcelDocument document = ExcelDocument.Create(filePath)) {
                ExcelSheet sheet = document.AddSheet("Stats");
                sheet.Cell(1, 1).Value(10d);
                sheet.Cell(2, 1).Value(12d);
                sheet.Cell(3, 1).Value(14d);
                sheet.Cell(4, 1).Value(18d);
                sheet.Cell(5, 1).Value(21d);
                sheet.Cell(1, 2).Value(10d);
                sheet.Cell(2, 2).Value(12d);
                sheet.Cell(3, 2).Value(14d);
                sheet.Cell(4, 2).Value(14d);
                sheet.Cell(5, 2).Value(21d);
                sheet.Cell(1, 3).Value(1d);
                sheet.Cell(2, 3).Value(2d);
                sheet.Cell(3, 3).Value(3d);
                sheet.Cell(4, 3).Value(4d);
                sheet.Cell(5, 3).Value(5d);
                sheet.Cell(6, 1).Value("Text");

                sheet.Cell(1, 4).Formula("VAR.P(A1:A5)");
                sheet.Cell(2, 4).Formula("VAR.S(A1:A5)");
                sheet.Cell(3, 4).Formula("STDEV.P(A1:A5)");
                sheet.Cell(4, 4).Formula("STDEV.S(A1:A5)");
                sheet.Cell(5, 4).Formula("PERCENTILE.INC(A1:A5,0)");
                sheet.Cell(6, 4).Formula("PERCENTILE.INC(A1:A5,0.25)");
                sheet.Cell(7, 4).Formula("PERCENTILE.INC(A1:A5,0.9)");
                sheet.Cell(8, 4).Formula("QUARTILE.INC(A1:A5,2)");
                sheet.Cell(9, 4).Formula("QUARTILE.INC(A1:A5,4)");
                sheet.Cell(10, 4).Formula("PERCENTILE.INC(A1:A5,1.5)");
                sheet.Cell(11, 4).Formula("QUARTILE.INC(A1:A5,5)");
                sheet.Cell(12, 4).Formula("STDEV.S(A1)");
                sheet.Cell(13, 4).Formula("SUMSQ(A1:A5)");
                sheet.Cell(14, 4).Formula("RANK.EQ(18,A1:A5,0)");
                sheet.Cell(15, 4).Formula("RANK.EQ(A3,A1:A5,1)");
                sheet.Cell(16, 4).Formula("RANK.EQ(15,A1:A5)");
                sheet.Cell(17, 4).Formula("RANK.AVG(14,B1:B5,0)");
                sheet.Cell(18, 4).Formula("RANK.AVG(14,B1:B5,1)");
                sheet.Cell(19, 4).Formula("PERCENTRANK.INC(A1:A5,18)");
                sheet.Cell(20, 4).Formula("PERCENTRANK.INC(A1:A5,16)");
                sheet.Cell(21, 4).Formula("PERCENTRANK.INC(A1:A5,5)");
                sheet.Cell(22, 4).Formula("PERCENTILE.EXC(A1:A5,0.25)");
                sheet.Cell(23, 4).Formula("QUARTILE.EXC(A1:A5,3)");
                sheet.Cell(24, 4).Formula("PERCENTRANK.EXC(A1:A5,18)");
                sheet.Cell(25, 4).Formula("PERCENTRANK.EXC(A1:A5,16)");
                sheet.Cell(26, 4).Formula("PERCENTILE.EXC(A1:A5,0.99)");
                sheet.Cell(27, 4).Formula("CORREL(A1:A5,C1:C5)");
                sheet.Cell(28, 4).Formula("SLOPE(A1:A5,C1:C5)");
                sheet.Cell(29, 4).Formula("INTERCEPT(A1:A5,C1:C5)");
                sheet.Cell(30, 4).Formula("RSQ(A1:A5,C1:C5)");
                sheet.Cell(31, 4).Formula("FORECAST.LINEAR(6,A1:A5,C1:C5)");
                sheet.Cell(32, 4).Formula("SLOPE(A1:A5,C1:C4)");
                sheet.Cell(33, 4).Formula("MEDIAN(A1:A5)");
                sheet.Cell(34, 4).Formula("LARGE(A1:A5,2)");
                sheet.Cell(35, 4).Formula("SMALL(A1:A5,3)");
                sheet.Cell(36, 4).Formula("MODE.SNGL(B1:B5)");
                sheet.Cell(37, 4).Formula("MODE(A1:A5)");
                sheet.Cell(38, 4).Formula("GEOMEAN(A1:A5)");
                sheet.Cell(39, 4).Formula("HARMEAN(A1:A5)");
                sheet.Cell(40, 4).Formula("AVERAGEA(A1:A6)");
                sheet.Cell(41, 4).Formula("MINA(A1:A6)");
                sheet.Cell(42, 4).Formula("MAXA(A1:A6)");
                sheet.Cell(43, 4).Formula("COUNTA(A1:A6)");
                sheet.Cell(44, 4).Formula("AVERAGEA(\"skip\",TRUE,FALSE,5)");
                sheet.Cell(45, 4).Formula("AVEDEV(A1:A5)");
                sheet.Cell(46, 4).Formula("DEVSQ(A1:A5)");
                sheet.Cell(47, 4).Formula("SUMXMY2(A1:A5,C1:C5)");
                sheet.Cell(48, 4).Formula("SUMX2MY2(A1:A5,C1:C5)");
                sheet.Cell(49, 4).Formula("SUMX2PY2(A1:A5,C1:C5)");
                sheet.Cell(50, 4).Formula("SUMXMY2(A1:A5,C1:C4)");
                sheet.Cell(51, 4).Formula("COVARIANCE.P(A1:A5,C1:C5)");
                sheet.Cell(52, 4).Formula("COVARIANCE.S(A1:A5,C1:C5)");
                sheet.Cell(53, 4).Formula("COVAR(A1:A5,C1:C5)");
                sheet.Cell(54, 4).Formula("COVARIANCE.P(A1:A5,C1:C4)");

                ExcelFormulaInspection before = sheet.InspectFormulas();
                Assert.Equal(54, before.TotalFormulas);
                Assert.Equal(44, before.SupportedFormulas);
                Assert.Contains("AVERAGEA", before.Capabilities.SupportedFunctions);
                Assert.Contains("MINA", before.Capabilities.SupportedFunctions);
                Assert.Contains("MAXA", before.Capabilities.SupportedFunctions);
                Assert.Contains("COUNTA", before.Capabilities.SupportedFunctions);
                Assert.Contains("MEDIAN", before.Capabilities.SupportedFunctions);
                Assert.Contains("LARGE", before.Capabilities.SupportedFunctions);
                Assert.Contains("SMALL", before.Capabilities.SupportedFunctions);
                Assert.Contains("MODE.SNGL", before.Capabilities.SupportedFunctions);
                Assert.Contains("MODE", before.Capabilities.SupportedFunctions);
                Assert.Contains("GEOMEAN", before.Capabilities.SupportedFunctions);
                Assert.Contains("HARMEAN", before.Capabilities.SupportedFunctions);
                Assert.Contains("AVEDEV", before.Capabilities.SupportedFunctions);
                Assert.Contains("DEVSQ", before.Capabilities.SupportedFunctions);
                Assert.Contains("SUMXMY2", before.Capabilities.SupportedFunctions);
                Assert.Contains("SUMX2MY2", before.Capabilities.SupportedFunctions);
                Assert.Contains("SUMX2PY2", before.Capabilities.SupportedFunctions);
                Assert.Contains("COVARIANCE.P", before.Capabilities.SupportedFunctions);
                Assert.Contains("COVARIANCE.S", before.Capabilities.SupportedFunctions);
                Assert.Contains("COVAR", before.Capabilities.SupportedFunctions);
                Assert.Contains("SUMSQ", before.Capabilities.SupportedFunctions);
                Assert.Contains("VAR.P", before.Capabilities.SupportedFunctions);
                Assert.Contains("VAR.S", before.Capabilities.SupportedFunctions);
                Assert.Contains("STDEV.P", before.Capabilities.SupportedFunctions);
                Assert.Contains("STDEV.S", before.Capabilities.SupportedFunctions);
                Assert.Contains("PERCENTILE.INC", before.Capabilities.SupportedFunctions);
                Assert.Contains("PERCENTILE.EXC", before.Capabilities.SupportedFunctions);
                Assert.Contains("QUARTILE.INC", before.Capabilities.SupportedFunctions);
                Assert.Contains("QUARTILE.EXC", before.Capabilities.SupportedFunctions);
                Assert.Contains("PERCENTRANK.INC", before.Capabilities.SupportedFunctions);
                Assert.Contains("PERCENTRANK.EXC", before.Capabilities.SupportedFunctions);
                Assert.Contains("RANK.EQ", before.Capabilities.SupportedFunctions);
                Assert.Contains("RANK.AVG", before.Capabilities.SupportedFunctions);
                Assert.Contains("CORREL", before.Capabilities.SupportedFunctions);
                Assert.Contains("SLOPE", before.Capabilities.SupportedFunctions);
                Assert.Contains("INTERCEPT", before.Capabilities.SupportedFunctions);
                Assert.Contains("RSQ", before.Capabilities.SupportedFunctions);
                Assert.Contains("FORECAST.LINEAR", before.Capabilities.SupportedFunctions);
                Assert.Contains(before.Formulas, formula => formula.CellReference == "D10" && !formula.IsSupportedByOfficeIMO);
                Assert.Contains(before.Formulas, formula => formula.CellReference == "D11" && !formula.IsSupportedByOfficeIMO);
                Assert.Contains(before.Formulas, formula => formula.CellReference == "D12" && !formula.IsSupportedByOfficeIMO);
                Assert.Contains(before.Formulas, formula => formula.CellReference == "D16" && !formula.IsSupportedByOfficeIMO);
                Assert.Contains(before.Formulas, formula => formula.CellReference == "D21" && !formula.IsSupportedByOfficeIMO);
                Assert.Contains(before.Formulas, formula => formula.CellReference == "D26" && !formula.IsSupportedByOfficeIMO);
                Assert.Contains(before.Formulas, formula => formula.CellReference == "D32" && !formula.IsSupportedByOfficeIMO);
                Assert.Contains(before.Formulas, formula => formula.CellReference == "D37" && !formula.IsSupportedByOfficeIMO);
                Assert.Contains(before.Formulas, formula => formula.CellReference == "D50" && !formula.IsSupportedByOfficeIMO);
                Assert.Contains(before.Formulas, formula => formula.CellReference == "D54" && !formula.IsSupportedByOfficeIMO);

                Assert.Equal(44, document.Calculate());
                ExcelFormulaInspection after = document.InspectFormulas();
                AssertCachedNumber(after, "D1", 16d);
                AssertCachedNumber(after, "D2", 20d);
                AssertCachedNumber(after, "D3", 4d);
                AssertCachedNumber(after, "D4", Math.Sqrt(20d), precision: 8);
                AssertCachedNumber(after, "D5", 10d);
                AssertCachedNumber(after, "D6", 12d);
                AssertCachedNumber(after, "D7", 19.8d);
                AssertCachedNumber(after, "D8", 14d);
                AssertCachedNumber(after, "D9", 21d);
                AssertCachedNumber(after, "D13", 1205d);
                AssertCachedNumber(after, "D14", 2d);
                AssertCachedNumber(after, "D15", 3d);
                AssertCachedNumber(after, "D17", 2.5d);
                AssertCachedNumber(after, "D18", 3.5d);
                AssertCachedNumber(after, "D19", 0.75d);
                AssertCachedNumber(after, "D20", 0.625d);
                AssertCachedNumber(after, "D22", 11d);
                AssertCachedNumber(after, "D23", 19.5d);
                AssertCachedNumber(after, "D24", 4d / 6d);
                AssertCachedNumber(after, "D25", 3.5d / 6d);
                AssertCachedNumber(after, "D27", 0.9899494936611666d, precision: 8);
                AssertCachedNumber(after, "D28", 2.8d);
                AssertCachedNumber(after, "D29", 6.6d);
                AssertCachedNumber(after, "D30", 0.98d);
                AssertCachedNumber(after, "D31", 23.4d);
                AssertCachedNumber(after, "D33", 14d);
                AssertCachedNumber(after, "D34", 18d);
                AssertCachedNumber(after, "D35", 14d);
                AssertCachedNumber(after, "D36", 14d);
                AssertCachedNumber(after, "D38", Math.Pow(10d * 12d * 14d * 18d * 21d, 1d / 5d), precision: 8);
                AssertCachedNumber(after, "D39", 5d / ((1d / 10d) + (1d / 12d) + (1d / 14d) + (1d / 18d) + (1d / 21d)), precision: 8);
                AssertCachedNumber(after, "D40", 12.5d);
                AssertCachedNumber(after, "D41", 0d);
                AssertCachedNumber(after, "D42", 21d);
                AssertCachedNumber(after, "D43", 6d);
                AssertCachedNumber(after, "D44", 1.5d);
                AssertCachedNumber(after, "D45", 3.6d);
                AssertCachedNumber(after, "D46", 80d);
                AssertCachedNumber(after, "D47", 754d);
                AssertCachedNumber(after, "D48", 1150d);
                AssertCachedNumber(after, "D49", 1260d);
                AssertCachedNumber(after, "D51", 5.6d);
                AssertCachedNumber(after, "D52", 7d);
                AssertCachedNumber(after, "D53", 5.6d);
                document.Save();
            }

            using (ExcelDocument document = ExcelDocument.Load(filePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                Assert.Empty(document.ValidateDocument());
            }
        }

        [Fact]
        public void Test_FormulaEvaluator_CalculatesRoundingReportFunctions() {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelFormulaEvaluator.RoundingFunctions.xlsx");

            using (ExcelDocument document = ExcelDocument.Create(filePath)) {
                ExcelSheet sheet = document.AddSheet("Rounding");
                sheet.Cell(1, 1).Formula("MROUND(23,5)");
                sheet.Cell(2, 1).Formula("MROUND(-23,-5)");
                sheet.Cell(3, 1).Formula("CEILING.MATH(23,5)");
                sheet.Cell(4, 1).Formula("FLOOR.MATH(23,5)");
                sheet.Cell(5, 1).Formula("CEILING.MATH(-23,5)");
                sheet.Cell(6, 1).Formula("CEILING.MATH(-23,5,1)");
                sheet.Cell(7, 1).Formula("FLOOR.MATH(-23,5)");
                sheet.Cell(8, 1).Formula("FLOOR.MATH(-23,5,1)");
                sheet.Cell(9, 1).Formula("MROUND(23,-5)");
                sheet.Cell(10, 1).Formula("ROUND(23.456,2)");
                sheet.Cell(11, 1).Formula("ROUND(1234,-2)");
                sheet.Cell(12, 1).Formula("ROUNDUP(23.451,2)");
                sheet.Cell(13, 1).Formula("ROUNDUP(1234,-2)");
                sheet.Cell(14, 1).Formula("ROUNDDOWN(23.459,2)");
                sheet.Cell(15, 1).Formula("ROUNDDOWN(1234,-2)");
                sheet.Cell(16, 1).Formula("TRUNC(23.459,2)");
                sheet.Cell(17, 1).Formula("TRUNC(1234,-2)");
                sheet.Cell(18, 1).Formula("INT(-23.1)");
                sheet.Cell(19, 1).Formula("CEILING(23,5)");
                sheet.Cell(20, 1).Formula("FLOOR(23,5)");
                sheet.Cell(21, 1).Formula("ROUND(23,16)");

                ExcelFormulaInspection before = sheet.InspectFormulas();
                Assert.Equal(21, before.TotalFormulas);
                Assert.Equal(19, before.SupportedFormulas);
                Assert.Contains("ROUND", before.Capabilities.SupportedFunctions);
                Assert.Contains("ROUNDUP", before.Capabilities.SupportedFunctions);
                Assert.Contains("ROUNDDOWN", before.Capabilities.SupportedFunctions);
                Assert.Contains("TRUNC", before.Capabilities.SupportedFunctions);
                Assert.Contains("INT", before.Capabilities.SupportedFunctions);
                Assert.Contains("CEILING", before.Capabilities.SupportedFunctions);
                Assert.Contains("FLOOR", before.Capabilities.SupportedFunctions);
                Assert.Contains("MROUND", before.Capabilities.SupportedFunctions);
                Assert.Contains("CEILING.MATH", before.Capabilities.SupportedFunctions);
                Assert.Contains("FLOOR.MATH", before.Capabilities.SupportedFunctions);
                Assert.Contains(before.Formulas, formula => formula.CellReference == "A9" && !formula.IsSupportedByOfficeIMO);
                Assert.Contains(before.Formulas, formula => formula.CellReference == "A21" && !formula.IsSupportedByOfficeIMO);

                Assert.Equal(19, document.Calculate());
                ExcelFormulaInspection after = document.InspectFormulas();
                Assert.Contains(after.Formulas, formula => formula.CellReference == "A1" && formula.CachedValue == "25");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "A2" && formula.CachedValue == "-25");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "A3" && formula.CachedValue == "25");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "A4" && formula.CachedValue == "20");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "A5" && formula.CachedValue == "-20");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "A6" && formula.CachedValue == "-25");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "A7" && formula.CachedValue == "-25");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "A8" && formula.CachedValue == "-20");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "A10" && formula.CachedValue == "23.46");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "A11" && formula.CachedValue == "1200");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "A12" && formula.CachedValue == "23.46");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "A13" && formula.CachedValue == "1300");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "A14" && formula.CachedValue == "23.45");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "A15" && formula.CachedValue == "1200");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "A16" && formula.CachedValue == "23.45");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "A17" && formula.CachedValue == "1200");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "A18" && formula.CachedValue == "-24");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "A19" && formula.CachedValue == "25");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "A20" && formula.CachedValue == "20");
                document.Save();
            }

            using (ExcelDocument document = ExcelDocument.Load(filePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                Assert.Empty(document.ValidateDocument());
            }
        }

        [Fact]
        public void Test_FormulaEvaluator_CalculatesChooseReportSelectors() {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelFormulaEvaluator.ChooseSelectors.xlsx");

            using (ExcelDocument document = ExcelDocument.Create(filePath)) {
                ExcelSheet sheet = document.AddSheet("Selectors");
                sheet.Cell(1, 1).Value(2d);
                sheet.Cell(2, 1).Value("EU");
                sheet.Cell(3, 1).Value("US");
                sheet.Cell(4, 1).Value("APAC");

                sheet.Cell(1, 3).Formula("CHOOSE(2,10,20,30)");
                sheet.Cell(2, 3).Formula("CHOOSE(A1,\"Draft\",\"Final\",\"Archived\")");
                sheet.Cell(3, 3).Formula("CHOOSE(MATCH(\"US\",A2:A4,0),100,200,300)");
                sheet.Cell(4, 3).Formula("TEXT(CHOOSE(3,0.1,0.2,0.3),\"0%\")");
                sheet.Cell(5, 3).Formula("CHOOSE(4,10,20,30)");

                ExcelFormulaInspection before = sheet.InspectFormulas();
                Assert.Equal(5, before.TotalFormulas);
                Assert.Equal(4, before.SupportedFormulas);
                Assert.Contains("CHOOSE", before.Capabilities.SupportedFunctions);
                Assert.Contains(before.Formulas, formula => formula.CellReference == "C5" && !formula.IsSupportedByOfficeIMO);

                Assert.Equal(4, document.Calculate());
                ExcelFormulaInspection after = document.InspectFormulas();
                Assert.Contains(after.Formulas, formula => formula.CellReference == "C1" && formula.CachedValue == "20");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "C2" && formula.CachedValue == "Final");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "C3" && formula.CachedValue == "200");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "C4" && formula.CachedValue == "30%");
                document.Save();
            }

            using (ExcelDocument document = ExcelDocument.Load(filePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                Assert.Empty(document.ValidateDocument());
            }
        }

        [Fact]
        public void Test_FormulaEvaluator_CalculatesInfoReportGuards() {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelFormulaEvaluator.InfoGuards.xlsx");

            using (ExcelDocument document = ExcelDocument.Create(filePath)) {
                ExcelSheet sheet = document.AddSheet("Info");
                sheet.Cell(1, 1).Value(42d);
                sheet.Cell(3, 1).Value("Ready");

                sheet.Cell(1, 3).Formula("ISBLANK(A2)");
                sheet.Cell(2, 3).Formula("ISNUMBER(A1)");
                sheet.Cell(3, 3).Formula("ISTEXT(A3)");
                sheet.Cell(4, 3).Formula("IF(ISBLANK(A2),\"Missing\",\"Present\")");
                sheet.Cell(5, 3).Formula("IF(ISNUMBER(A1),A1*2,0)");
                sheet.Cell(6, 3).Formula("ISBLANK(\"\")");
                sheet.Cell(7, 3).Formula("ISNUMBER(A3)");
                sheet.Cell(8, 3).Formula("ISTEXT(A2)");
                sheet.Cell(9, 3).Formula("ISBLANK(A2,A3)");

                ExcelFormulaInspection before = sheet.InspectFormulas();
                Assert.Equal(9, before.TotalFormulas);
                Assert.Equal(8, before.SupportedFormulas);
                Assert.Contains("ISBLANK", before.Capabilities.SupportedFunctions);
                Assert.Contains("ISNUMBER", before.Capabilities.SupportedFunctions);
                Assert.Contains("ISTEXT", before.Capabilities.SupportedFunctions);
                Assert.Contains(before.Formulas, formula => formula.CellReference == "C9" && !formula.IsSupportedByOfficeIMO);

                Assert.Equal(8, document.Calculate());
                ExcelFormulaInspection after = document.InspectFormulas();
                Assert.Contains(after.Formulas, formula => formula.CellReference == "C1" && formula.CachedValue == "1");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "C2" && formula.CachedValue == "1");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "C3" && formula.CachedValue == "1");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "C4" && formula.CachedValue == "Missing");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "C5" && formula.CachedValue == "84");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "C6" && formula.CachedValue == "0");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "C7" && formula.CachedValue == "0");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "C8" && formula.CachedValue == "0");
                document.Save();
            }

            using (ExcelDocument document = ExcelDocument.Load(filePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                Assert.Empty(document.ValidateDocument());
            }
        }

        [Fact]
        public void Test_FormulaEvaluator_CalculatesErrorInfoReportGuards() {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelFormulaEvaluator.ErrorInfoGuards.xlsx");

            using (ExcelDocument document = ExcelDocument.Create(filePath)) {
                ExcelSheet sheet = document.AddSheet("Info");
                sheet.Cell(1, 1).Value("East");
                sheet.Cell(2, 1).Value("West");
                sheet.Cell(1, 2).Value(10d);
                sheet.Cell(2, 2).Value(0d);

                sheet.Cell(1, 4).Formula("ISERROR(XLOOKUP(\"North\",A1:A2,B1:B2))");
                sheet.Cell(2, 4).Formula("ISNA(XLOOKUP(\"North\",A1:A2,B1:B2))");
                sheet.Cell(3, 4).Formula("ISERR(FIND(\"z\",\"abc\"))");
                sheet.Cell(4, 4).Formula("ISERROR(FIND(\"a\",\"abc\"))");
                sheet.Cell(5, 4).Formula("IF(ISERROR(XLOOKUP(\"North\",A1:A2,B1:B2)),\"Missing\",\"Found\")");
                sheet.Cell(6, 4).Formula("IF(ISNA(#N/A),\"NA\",\"Other\")");
                sheet.Cell(7, 4).Formula("IF(ISERR(#DIV/0!),\"Err\",\"Other\")");
                sheet.Cell(8, 4).Formula("ISERROR(B1/B2)");
                sheet.Cell(9, 4).Formula("ISNA(FIND(\"z\",\"abc\"))");
                sheet.Cell(10, 4).Formula("ISERR(#N/A)");
                sheet.Cell(11, 4).Formula("ISERROR(\"text\",A1)");

                ExcelFormulaInspection before = sheet.InspectFormulas();
                Assert.Equal(11, before.TotalFormulas);
                Assert.Equal(10, before.SupportedFormulas);
                Assert.Contains("ISERROR", before.Capabilities.SupportedFunctions);
                Assert.Contains("ISERR", before.Capabilities.SupportedFunctions);
                Assert.Contains("ISNA", before.Capabilities.SupportedFunctions);
                Assert.Contains(before.Formulas, formula => formula.CellReference == "D11" && !formula.IsSupportedByOfficeIMO);

                Assert.Equal(10, document.Calculate());
                ExcelFormulaInspection after = document.InspectFormulas();
                Assert.Contains(after.Formulas, formula => formula.CellReference == "D1" && formula.CachedValue == "1");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "D2" && formula.CachedValue == "1");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "D3" && formula.CachedValue == "1");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "D4" && formula.CachedValue == "0");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "D5" && formula.CachedValue == "Missing");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "D6" && formula.CachedValue == "NA");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "D7" && formula.CachedValue == "Err");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "D8" && formula.CachedValue == "1");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "D9" && formula.CachedValue == "0");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "D10" && formula.CachedValue == "0");
                document.Save();
            }

            using (ExcelDocument document = ExcelDocument.Load(filePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                Assert.Empty(document.ValidateDocument());
            }
        }

        [Fact]
        public void Test_FormulaEvaluator_CalculatesIfNaReportFallbacks() {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelFormulaEvaluator.IfNaFallbacks.xlsx");

            using (ExcelDocument document = ExcelDocument.Create(filePath)) {
                ExcelSheet sheet = document.AddSheet("Info");
                sheet.Cell(1, 1).Value("East");
                sheet.Cell(2, 1).Value("West");
                sheet.Cell(1, 2).Value(10d);
                sheet.Cell(2, 2).Value(20d);

                sheet.Cell(1, 4).Formula("IFNA(XLOOKUP(\"North\",A1:A2,B1:B2),\"Missing\")");
                sheet.Cell(2, 4).Formula("IFNA(XLOOKUP(\"East\",A1:A2,B1:B2),\"Missing\")");
                sheet.Cell(3, 4).Formula("IFNA(#N/A,\"NA\")");
                sheet.Cell(4, 4).Formula("IFNA(#DIV/0!,\"NA\")");
                sheet.Cell(5, 4).Formula("IFERROR(#DIV/0!,\"Any\")");
                sheet.Cell(6, 4).Formula("IFERROR(#N/A,\"Any\")");
                sheet.Cell(7, 4).Formula("IFNA(FIND(\"z\",\"abc\"),\"NA\")");
                sheet.Cell(8, 4).Formula("IFNA(\"ready\",\"NA\")");
                sheet.Cell(9, 4).Formula("IFNA(XLOOKUP(\"North\",A1:A2,B1:B2),A1)");
                sheet.Cell(10, 4).Formula("IFNA(\"text\",A1,B1)");

                ExcelFormulaInspection before = sheet.InspectFormulas();
                Assert.Equal(10, before.TotalFormulas);
                Assert.Equal(9, before.SupportedFormulas);
                Assert.Contains("IFNA", before.Capabilities.SupportedFunctions);
                Assert.Contains(before.Formulas, formula => formula.CellReference == "D10" && !formula.IsSupportedByOfficeIMO);

                Assert.Equal(9, document.Calculate());
                ExcelFormulaInspection after = document.InspectFormulas();
                Assert.Contains(after.Formulas, formula => formula.CellReference == "D1" && formula.CachedValue == "Missing");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "D2" && formula.CachedValue == "10");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "D3" && formula.CachedValue == "NA");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "D4" && formula.CachedValue == "#DIV/0!");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "D5" && formula.CachedValue == "Any");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "D6" && formula.CachedValue == "Any");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "D7" && formula.CachedValue == "#VALUE!");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "D8" && formula.CachedValue == "ready");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "D9" && formula.CachedValue == "East");
                document.Save();
            }

            using (ExcelDocument document = ExcelDocument.Load(filePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                Assert.Empty(document.ValidateDocument());
            }
        }

        [Fact]
        public void Test_FormulaEvaluator_CalculatesFormulaInspectionReportFunctions() {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelFormulaEvaluator.FormulaInspectionFunctions.xlsx");

            using (ExcelDocument document = ExcelDocument.Create(filePath)) {
                ExcelSheet source = document.AddSheet("Source Data");
                source.Cell(1, 1).Value(2d);
                source.Cell(1, 2).Value(3d);
                source.Cell(1, 3).Formula("A1+B1");

                ExcelSheet sheet = document.AddSheet("Info");
                sheet.Cell(1, 1).Value(10d);
                sheet.Cell(1, 2).Value(5d);
                sheet.Cell(1, 3).Formula("A1+B1");
                sheet.Cell(2, 3).Formula("IF(A1>3,\"High\",\"Low\")");

                sheet.Cell(1, 4).Formula("ISFORMULA(C1)");
                sheet.Cell(2, 4).Formula("ISFORMULA(A1)");
                sheet.Cell(3, 4).Formula("FORMULATEXT(C1)");
                sheet.Cell(4, 4).Formula("FORMULATEXT(C2)");
                sheet.Cell(5, 4).Formula("IF(ISFORMULA(C2),FORMULATEXT(C2),\"Missing\")");
                sheet.Cell(6, 4).Formula("LEN(FORMULATEXT(C1))");
                sheet.Cell(7, 4).Formula("ISFORMULA('Source Data'!C1)");
                sheet.Cell(8, 4).Formula("FORMULATEXT('Source Data'!C1)");
                sheet.Cell(9, 4).Formula("FORMULATEXT(A1)");
                sheet.Cell(10, 4).Formula("ISFORMULA(A1:B1)");

                ExcelFormulaInspection before = document.InspectFormulas();
                Assert.Equal(13, before.TotalFormulas);
                Assert.Equal(11, before.SupportedFormulas);
                Assert.Contains("ISFORMULA", before.Capabilities.SupportedFunctions);
                Assert.Contains("FORMULATEXT", before.Capabilities.SupportedFunctions);
                Assert.Contains(before.Formulas, formula => formula.SheetName == "Info" && formula.CellReference == "D9" && !formula.IsSupportedByOfficeIMO);
                Assert.Contains(before.Formulas, formula => formula.SheetName == "Info" && formula.CellReference == "D10" && !formula.IsSupportedByOfficeIMO);

                Assert.Equal(11, document.Calculate());
                ExcelFormulaInspection after = document.InspectFormulas();
                Assert.Contains(after.Formulas, formula => formula.SheetName == "Info" && formula.CellReference == "D1" && formula.CachedValue == "1");
                Assert.Contains(after.Formulas, formula => formula.SheetName == "Info" && formula.CellReference == "D2" && formula.CachedValue == "0");
                Assert.Contains(after.Formulas, formula => formula.SheetName == "Info" && formula.CellReference == "D3" && formula.CachedValue == "=A1+B1");
                Assert.Contains(after.Formulas, formula => formula.SheetName == "Info" && formula.CellReference == "D4" && formula.CachedValue == "=IF(A1>3,\"High\",\"Low\")");
                Assert.Contains(after.Formulas, formula => formula.SheetName == "Info" && formula.CellReference == "D5" && formula.CachedValue == "=IF(A1>3,\"High\",\"Low\")");
                Assert.Contains(after.Formulas, formula => formula.SheetName == "Info" && formula.CellReference == "D6" && formula.CachedValue == "6");
                Assert.Contains(after.Formulas, formula => formula.SheetName == "Info" && formula.CellReference == "D7" && formula.CachedValue == "1");
                Assert.Contains(after.Formulas, formula => formula.SheetName == "Info" && formula.CellReference == "D8" && formula.CachedValue == "=A1+B1");
                document.Save();
            }

            using (ExcelDocument document = ExcelDocument.Load(filePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                Assert.Empty(document.ValidateDocument());
            }
        }

        [Fact]
        public void Test_FormulaEvaluator_CalculatesReferenceShapeReportFunctions() {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelFormulaEvaluator.ReferenceShapeFunctions.xlsx");

            using (ExcelDocument document = ExcelDocument.Create(filePath)) {
                document.AddSheet("Source Data");

                ExcelSheet sheet = document.AddSheet("Reference");
                sheet.Cell(1, 4).Formula("ROW(A5)");
                sheet.Cell(2, 4).Formula("COLUMN(C1)");
                sheet.Cell(3, 4).Formula("ROWS(A1:B3)");
                sheet.Cell(4, 4).Formula("COLUMNS(A1:B3)");
                sheet.Cell(5, 4).Formula("ROW('Source Data'!D5)");
                sheet.Cell(6, 4).Formula("COLUMN('Source Data'!D5)");
                sheet.Cell(7, 4).Formula("ROWS('Source Data'!B2:D5)");
                sheet.Cell(8, 4).Formula("COLUMNS('Source Data'!B2:D5)");
                sheet.Cell(9, 4).Formula("ROW()");
                sheet.Cell(10, 4).Formula("ROWS(A1,B1)");

                ExcelFormulaInspection before = document.InspectFormulas();
                Assert.Equal(10, before.TotalFormulas);
                Assert.Equal(9, before.SupportedFormulas);
                Assert.Contains("ROW", before.Capabilities.SupportedFunctions);
                Assert.Contains("COLUMN", before.Capabilities.SupportedFunctions);
                Assert.Contains("ROWS", before.Capabilities.SupportedFunctions);
                Assert.Contains("COLUMNS", before.Capabilities.SupportedFunctions);
                Assert.Contains(before.Formulas, formula => formula.SheetName == "Reference" && formula.CellReference == "D9" && formula.IsSupportedByOfficeIMO);
                Assert.Contains(before.Formulas, formula => formula.SheetName == "Reference" && formula.CellReference == "D10" && !formula.IsSupportedByOfficeIMO);

                Assert.Equal(9, document.Calculate());
                ExcelFormulaInspection after = document.InspectFormulas();
                Assert.Contains(after.Formulas, formula => formula.SheetName == "Reference" && formula.CellReference == "D1" && formula.CachedValue == "5");
                Assert.Contains(after.Formulas, formula => formula.SheetName == "Reference" && formula.CellReference == "D2" && formula.CachedValue == "3");
                Assert.Contains(after.Formulas, formula => formula.SheetName == "Reference" && formula.CellReference == "D3" && formula.CachedValue == "3");
                Assert.Contains(after.Formulas, formula => formula.SheetName == "Reference" && formula.CellReference == "D4" && formula.CachedValue == "2");
                Assert.Contains(after.Formulas, formula => formula.SheetName == "Reference" && formula.CellReference == "D5" && formula.CachedValue == "5");
                Assert.Contains(after.Formulas, formula => formula.SheetName == "Reference" && formula.CellReference == "D6" && formula.CachedValue == "4");
                Assert.Contains(after.Formulas, formula => formula.SheetName == "Reference" && formula.CellReference == "D7" && formula.CachedValue == "4");
                Assert.Contains(after.Formulas, formula => formula.SheetName == "Reference" && formula.CellReference == "D8" && formula.CachedValue == "3");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "D9" && formula.CachedValue == "9");
                document.Save();
            }

            using (ExcelDocument document = ExcelDocument.Load(filePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                Assert.Empty(document.ValidateDocument());
            }
        }

        [Fact]
        public void Test_FormulaEvaluator_CalculatesWorkdaySchedulingFunctions() {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelFormulaEvaluator.WorkdayFunctions.xlsx");

            using (ExcelDocument document = ExcelDocument.Create(filePath)) {
                ExcelSheet sheet = document.AddSheet("Schedule");
                sheet.Cell(1, 1).Value(new DateTime(2026, 5, 28));
                sheet.Cell(1, 2).Value(new DateTime(2026, 5, 29));
                sheet.Cell(2, 2).Value(new DateTime(2026, 6, 1));

                sheet.Cell(1, 4).Formula("TEXT(WORKDAY(A1,1),\"yyyy-mm-dd\")");
                sheet.Cell(2, 4).Formula("TEXT(WORKDAY(A1,1,B1:B1),\"yyyy-mm-dd\")");
                sheet.Cell(3, 4).Formula("TEXT(WORKDAY(A1,1,B1:B2),\"yyyy-mm-dd\")");
                sheet.Cell(4, 4).Formula("TEXT(WORKDAY(A1,-3),\"yyyy-mm-dd\")");
                sheet.Cell(5, 4).Formula("TEXT(WORKDAY.INTL(A1,2,\"0000110\"),\"yyyy-mm-dd\")");
                sheet.Cell(6, 4).Formula("TEXT(WORKDAY.INTL(A1,1,11),\"yyyy-mm-dd\")");

                ExcelFormulaInspection before = sheet.InspectFormulas();
                Assert.Equal(6, before.TotalFormulas);
                Assert.Equal(6, before.SupportedFormulas);
                Assert.Contains("WORKDAY", before.Capabilities.SupportedFunctions);
                Assert.Contains("WORKDAY.INTL", before.Capabilities.SupportedFunctions);

                Assert.Equal(6, document.Calculate());
                ExcelFormulaInspection after = document.InspectFormulas();
                Assert.Contains(after.Formulas, formula => formula.CellReference == "D1" && formula.CachedValue == "2026-05-29");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "D2" && formula.CachedValue == "2026-06-01");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "D3" && formula.CachedValue == "2026-06-02");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "D4" && formula.CachedValue == "2026-05-25");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "D5" && formula.CachedValue == "2026-06-01");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "D6" && formula.CachedValue == "2026-05-29");
                document.Save();
            }

            using (ExcelDocument document = ExcelDocument.Load(filePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                Assert.Empty(document.ValidateDocument());
            }
        }

        [Fact]
        public void Test_FormulaEvaluator_CalculatesSubtotalAndCountBlankReportFunctions() {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelFormulaEvaluator.SubtotalCountBlank.xlsx");

            using (ExcelDocument document = ExcelDocument.Create(filePath)) {
                ExcelSheet sheet = document.AddSheet("Audit");
                sheet.Cell(1, 1).Value(10d);
                sheet.Cell(2, 1).Value(20d);
                sheet.Cell(4, 1).Value("North");
                sheet.Cell(5, 1).Value(string.Empty);
                sheet.Cell(6, 1).Formula("A1+A2");

                sheet.Cell(1, 3).Formula("COUNTBLANK(A1:A6)");
                sheet.Cell(2, 3).Formula("SUBTOTAL(9,A1:A6)");
                sheet.Cell(3, 3).Formula("SUBTOTAL(1,A1:A6)");
                sheet.Cell(4, 3).Formula("SUBTOTAL(2,A1:A6)");
                sheet.Cell(5, 3).Formula("SUBTOTAL(3,A1:A6)");
                sheet.Cell(6, 3).Formula("SUBTOTAL(4,A1:A6)");
                sheet.Cell(7, 3).Formula("SUBTOTAL(5,A1:A6)");
                sheet.Cell(8, 3).Formula("SUBTOTAL(109,A1:A2,A6:A6)");
                sheet.Cell(9, 3).Formula("SUBTOTAL(6,A1:A6)");

                ExcelFormulaInspection before = sheet.InspectFormulas();
                Assert.Equal(10, before.TotalFormulas);
                Assert.Equal(9, before.SupportedFormulas);
                Assert.Contains("COUNTBLANK", before.Capabilities.SupportedFunctions);
                Assert.Contains("SUBTOTAL", before.Capabilities.SupportedFunctions);
                Assert.Contains(before.Formulas, formula => formula.CellReference == "C9" && !formula.IsSupportedByOfficeIMO);

                Assert.Equal(9, document.Calculate());
                ExcelFormulaInspection after = document.InspectFormulas();
                Assert.Contains(after.Formulas, formula => formula.CellReference == "C1" && formula.CachedValue == "2");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "C2" && formula.CachedValue == "60");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "C3" && formula.CachedValue == "20");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "C4" && formula.CachedValue == "3");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "C5" && formula.CachedValue == "4");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "C6" && formula.CachedValue == "30");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "C7" && formula.CachedValue == "10");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "C8" && formula.CachedValue == "60");
                document.Save();
            }

            using (ExcelDocument document = ExcelDocument.Load(filePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                Assert.Empty(document.ValidateDocument());
            }
        }

        private static void AssertCachedNumber(ExcelFormulaInspection inspection, string cellReference, double expected, int precision = 10) {
            ExcelFormulaCellInfo formula = Assert.Single(inspection.Formulas, item => item.CellReference == cellReference);
            Assert.NotNull(formula.CachedValue);
            Assert.True(double.TryParse(formula.CachedValue, System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out double actual));
            Assert.Equal(expected, actual, precision);
        }

        [Fact]
        public void Test_FormulaEvaluator_CalculatesIfsAndSwitchReportBranches() {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelFormulaEvaluator.IfsSwitch.xlsx");

            using (ExcelDocument document = ExcelDocument.Create(filePath)) {
                ExcelSheet sheet = document.AddSheet("Sales");
                sheet.Cell(1, 1).Value("Region");
                sheet.Cell(1, 2).Value("Amount");
                sheet.Cell(1, 3).Value("Owner");
                sheet.Cell(2, 1).Value("East");
                sheet.Cell(2, 2).Value(10d);
                sheet.Cell(2, 3).Value("Alice");
                sheet.Cell(3, 1).Value("West");
                sheet.Cell(3, 2).Value(20d);
                sheet.Cell(3, 3).Value("Bob");
                sheet.Cell(4, 1).Value("North");
                sheet.Cell(4, 2).Value(5d);
                sheet.Cell(4, 3).Value("Nina");

                sheet.Cell(1, 5).Formula("IFS(B2>=20,\"High\",B2>=10,\"Medium\",TRUE,\"Low\")");
                sheet.Cell(2, 5).Formula("IFS(B4>=20,\"High\",B4>=10,\"Medium\",TRUE,\"Low\")");
                sheet.Cell(3, 5).Formula("SWITCH(A3,\"East\",\"Priority\",\"West\",\"Standard\",\"Other\")");
                sheet.Cell(4, 5).Formula("SWITCH(XLOOKUP(\"East\",A2:A4,C2:C4),\"Alice\",\"Owner A\",\"Ann\",\"Owner Ann\",\"Other\")");
                sheet.Cell(5, 5).Formula("SWITCH(A4,\"East\",1,\"West\",2,0)");
                sheet.Cell(6, 5).Formula("IFS(A2=\"East\",TEXT(B2,\"0.0\"),TRUE,\"Missing\")");

                ExcelFormulaInspection before = sheet.InspectFormulas();
                Assert.Equal(6, before.TotalFormulas);
                Assert.Equal(6, before.SupportedFormulas);
                Assert.Contains("IFS", before.Capabilities.SupportedFunctions);
                Assert.Contains("SWITCH", before.Capabilities.SupportedFunctions);

                Assert.Equal(6, document.Calculate());
                ExcelFormulaInspection after = document.InspectFormulas();
                Assert.Contains(after.Formulas, formula => formula.CellReference == "E1" && formula.CachedValue == "Medium");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "E2" && formula.CachedValue == "Low");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "E3" && formula.CachedValue == "Standard");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "E4" && formula.CachedValue == "Owner A");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "E5" && formula.CachedValue == "0");
                Assert.Contains(after.Formulas, formula => formula.CellReference == "E6" && formula.CachedValue == "10.0");
                document.Save();
            }

            using (ExcelDocument document = ExcelDocument.Load(filePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                Assert.Empty(document.ValidateDocument());
            }
        }

        [Fact]
        public void Test_FormulaInspection_ReportsDependenciesAndIssues() {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelFormulaEvaluator.DependencyDiagnostics.xlsx");

            using (ExcelDocument document = ExcelDocument.Create(filePath)) {
                ExcelSheet sheet = document.AddSheet("Sales");
                sheet.Cell(1, 1).Value(10d);
                sheet.Cell(1, 2).Formula("A1+5");
                sheet.Cell(1, 3).Formula("B1+1");
                sheet.Cell(1, 4).Formula("D1+1");
                sheet.Cell(1, 5).Formula("UNSUPPORTED(B1)");

                ExcelFormulaInspection inspection = sheet.InspectFormulas();

                Assert.True(inspection.HasDependencyIssues);
                Assert.True(inspection.DependencyIssueCount >= 3);

                ExcelFormulaCellInfo dependent = Assert.Single(inspection.Formulas, formula => formula.CellReference == "C1");
                Assert.Contains("Sales!B1", dependent.Dependencies);
                Assert.Contains(dependent.DependencyIssues, issue => issue.Contains("Sales!B1", System.StringComparison.OrdinalIgnoreCase)
                    && issue.Contains("without a cached result", System.StringComparison.OrdinalIgnoreCase));

                ExcelFormulaCellInfo circular = Assert.Single(inspection.Formulas, formula => formula.CellReference == "D1");
                Assert.Contains("Sales!D1", circular.Dependencies);
                Assert.Contains(circular.DependencyIssues, issue => issue.Contains("own formula cell", System.StringComparison.OrdinalIgnoreCase));

                ExcelFormulaCellInfo unsupportedDependency = Assert.Single(inspection.Formulas, formula => formula.CellReference == "E1");
                Assert.Contains("Sales!B1", unsupportedDependency.Dependencies);

                var exception = Assert.Throws<System.InvalidOperationException>(() => inspection.EnsureNoDependencyIssues());
                Assert.Contains("Formula dependency issues", exception.Message);
            }
        }

        [Fact]
        public void Test_FormulaInspection_BuildsWorkbookDependencyGraph() {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelFormulaEvaluator.DependencyGraph.xlsx");

            using (ExcelDocument document = ExcelDocument.Create(filePath)) {
                ExcelSheet sales = document.AddSheet("Sales");
                sales.Cell(1, 1).Value(10d);
                sales.Cell(1, 2).Formula("A1+5");
                sales.Cell(1, 3).Formula("B1+1");

                ExcelSheet summary = document.AddSheet("Summary");
                summary.Cell(1, 1).Formula("Sales!C1*2");

                ExcelFormulaInspection inspection = document.InspectFormulas();
                ExcelFormulaDependencyGraph graph = inspection.DependencyGraph;

                Assert.Equal(3, graph.NodeCount);

                ExcelFormulaDependencyNode? salesB1 = graph.FindNode("Sales", "B1");
                Assert.NotNull(salesB1);
                Assert.Contains("Sales!A1", salesB1!.Dependencies);
                Assert.Contains("Sales!C1", salesB1.Dependents);

                ExcelFormulaDependencyNode? salesC1 = graph.FindNode("Sales", "C1");
                Assert.NotNull(salesC1);
                Assert.Contains("Sales!B1", salesC1!.Dependencies);
                Assert.Contains("Summary!A1", salesC1.Dependents);

                ExcelFormulaDependencyNode? summaryA1 = graph.FindNode("Summary", "A1");
                Assert.NotNull(summaryA1);
                Assert.Contains("Sales!C1", summaryA1!.Dependencies);
                Assert.Empty(summaryA1.Dependents);

                string markdown = graph.ToMarkdown();
                Assert.Contains("Sales!B1", markdown);
                Assert.Contains("Summary!A1", markdown);
            }
        }
    }
}
