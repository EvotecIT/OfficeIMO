using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Theory]
        [InlineData("numeric_expression", "Calc+Nested", "511")]
        [InlineData("index_reference", "SUM(Picked)", "170")]
        [InlineData("offset_reference", "SUM(Shifted)", "40")]
        [InlineData("local_scope", "Rate+'Data'!Rate", "12")]
        [InlineData("function_arguments", "Guarded", "11")]
        [InlineData("text_expression", "Textual", "Rate=7")]
        [InlineData("named_array", "SUM(Generated)", "21")]
        [InlineData("nested_named_array", "SUM(FILTER(Generated,SEQUENCE(3)>1))", "18")]
        public void FormulaEvaluator_NamedExpressionsResolveTypedValuesAndReferences(string caseId, string formula, string expected) {
            using var document = ExcelDocument.Create();
            var data = CreateLookupModeSheet(document);
            var report = document.AddSheet("Report");
            AddFormulaName(document, "Calc", "SUM(Data!$A$1:$A$6)*2");
            AddFormulaName(document, "Nested", "Calc/2+1");
            AddFormulaName(document, "Picked", "INDEX(Data!$A$1:$B$6,0,1)");
            AddFormulaName(document, "Shifted", "OFFSET(Data!$A$1,1,0,2,1)");
            AddFormulaName(document, "Rate", "2");
            AddFormulaName(document, "Rate", "5", 0);
            AddFormulaName(document, "Rate", "7", 1);
            AddFormulaName(document, "Guarded", "IFERROR(INDEX(Data!$A$1:$A$6,99),11)");
            AddFormulaName(document, "Textual", "CONCAT(\"Rate=\",Rate)");
            AddFormulaName(document, "Generated", "SEQUENCE(3,2)");
            report.Cell(1, 1).Formula(formula);
            Assert.Equal(1, document.Calculate());
            AssertFormulaCache(report, 1, 1, expected);
            Assert.True(Assert.Single(report.InspectFormulas().Formulas).IsSupportedByOfficeIMO, caseId);
        }

        /// <summary>Excel stores a relative reference in a name as seen from A1 and reads it from the cell that uses the name.</summary>
        [Theory]
        [InlineData(".xlsx")]
        [InlineData(".xlsb")]
        [InlineData(".xls")]
        public void FormulaEvaluator_RelativeNamesFollowTheCellThatUsesThem(string extension) {
            string path = Path.Combine(_directoryWithFiles, "ExcelFormulaEvaluator.RelativeNames" + extension);
            using (var document = ExcelDocument.Create()) {
                var data = document.AddSheet("Data");
                for (int row = 1; row <= 3; row++) data.Cell(row, 1).Value(row * 10d);
                AddFormulaName(document, "SameRow", "Data!$A1");
                AddFormulaName(document, "RowAbove", "Data!$A1048576");
                AddFormulaName(document, "SoFar", "SUM(Data!$A$1:$A1)");
                AddFormulaName(document, "_Growing", "Data!$A$1:$A1");
                AddFormulaName(document, "_Reversed", "Data!$A3:$A$1");
                AddFormulaName(document, "WholeColumn", "Data!$A:$A");
                AddFormulaName(document, "WholeRow", "Data!$5:$5");
                data.Cell(5, 10).Value(7d);
                for (int row = 1; row <= 3; row++) {
                    data.Cell(row, 3).Formula("SameRow*2");
                    data.Cell(row, 5).Formula("SoFar");
                }
                data.Cell(3, 4).Formula("RowAbove");
                data.Cell(2, 6).Formula("SUM(_Growing)");
                data.Cell(2, 7).Formula("SUM(_Reversed)");
                data.Cell(2, 8).Formula("SUM(WholeColumn)");
                data.Cell(2, 9).Formula("SUM(WholeRow)");
                document.Calculate();
                document.Save(path);
            }

            using (var document = ExcelDocument.Load(path)) {
                var data = document["Data"];
                data.Cell(2, 1).Value(21d);
                document.Calculate();
                AssertFormulaCache(data, 1, 3, "20");
                AssertFormulaCache(data, 2, 3, "42");
                AssertFormulaCache(data, 3, 3, "60");
                AssertFormulaCache(data, 3, 4, "21");
                AssertFormulaCache(data, 2, 5, "31");
                AssertFormulaCache(data, 3, 5, "61");
                AssertFormulaCache(data, 2, 6, "31");
                AssertFormulaCache(data, 2, 7, "61");
                AssertFormulaCache(data, 2, 8, "61");
                AssertFormulaCache(data, 2, 9, "7");
                Assert.Contains("Data!A2", Assert.Single(data.InspectFormulas().Formulas, cell => cell.CellReference == "C2").Dependencies);
            }
        }

        [Fact]
        public void FormulaEvaluator_NamedExpressionsRefreshAndPreserveSavedCaches() {
            using var document = ExcelDocument.Create();
            var data = CreateLookupModeSheet(document);
            var report = document.AddSheet("Report");
            AddFormulaName(document, "Total", "SUM(Data!$A$1:$A$6)");
            report.Cell(1, 1).Formula("Total*2");
            Assert.Equal(1, document.Calculate());
            AssertFormulaCache(report, 1, 1, "340");
            data.Cell(6, 1).Value(60d);
            Assert.Equal(1, document.Calculate());
            AssertFormulaCache(report, 1, 1, "360");
            Assert.Single(document.SdkSnapshot().WorkbookPart!.Workbook.DefinedNames!.Elements<DefinedName>());
            AddFormulaName(document, "Total", "SUM(Data!$A$1:$A$6)+1");
            Assert.Equal(1, document.Calculate());
            AssertFormulaCache(report, 1, 1, "362");
            using var saved = new MemoryStream();
            document.Save(saved);
            saved.Position = 0;
            using var reopened = ExcelDocument.Load(saved);
            AssertFormulaCache(reopened.Sheets[1], 1, 1, "362");
            Assert.Equal(1, reopened.Calculate());
            AssertFormulaCache(reopened.Sheets[1], 1, 1, "362");
        }

        [Fact]
        public void FormulaEvaluator_NamedFormulaAuthoringCalculatesScopesAndRoundTrips() {
            using var document = ExcelDocument.Create();
            var data = CreateLookupModeSheet(document);
            var report = document.AddSheet("Report");
            document.SetNamedFormula("Total", "=0", save: false);
            document.SetNamedFormula("tOtAl", "=SUM(Data!$A$1:$A$6)*2", save: false);
            Assert.Equal("SUM(Data!$A$1:$A$6)*2", document.GetNamedRangeText("TOTAL"));
            data.SetNamedFormula("Rate", "5", save: false, hidden: true);
            report.SetNamedFormula("Rate", "7", save: false);
            report.Cell(1, 1).Formula("Total+Rate+Data!Rate");
            Assert.Equal(1, document.Calculate());
            AssertFormulaCache(report, 1, 1, "352");
            using var saved = new MemoryStream();
            document.Save(saved);
            saved.Position = 0;
            using var reopened = ExcelDocument.Load(saved);
            Assert.Equal(3, reopened.SdkSnapshot().WorkbookPart!.Workbook.DefinedNames!.Elements<DefinedName>().Count());
            AssertFormulaCache(reopened.Sheets[1], 1, 1, "352");
            Assert.Equal(1, reopened.Calculate());
            AssertFormulaCache(reopened.Sheets[1], 1, 1, "352");
        }

        [Fact]
        public void FormulaEvaluator_NameChangesInvalidateCachePreflightAndPersistDirtyState() {
            using var document = ExcelDocument.Create();
            var source = document.AddSheet("Data");
            source.Cell(1, 1).Value(3d);
            source.Cell(2, 1).Value(6d);
            var report = document.AddSheet("Report");
            document.SetNamedFormula("Rate", "1", save: false);
            document.SetNamedRange("Chosen", "Data!A1", save: false);
            report.Cell(1, 1).Formula("Rate*2");
            report.Cell(1, 2).Formula("Chosen");
            Assert.Equal(2, document.Calculate());
            Assert.All(report.InspectFormulas().Formulas, formula => Assert.False(formula.IsDirty));
            Assert.True(document.InspectFeatures().Can(ExcelPreflightCapability.UseCachedFormulaValues));

            document.SetNamedFormula("Rate", "3", save: false);
            AssertFormulaCache(report, 1, 1, "2");
            Assert.All(report.InspectFormulas().Formulas, formula => Assert.True(formula.IsDirty));
            Assert.False(document.InspectFeatures().Can(ExcelPreflightCapability.UseCachedFormulaValues));
            Assert.False(document.InspectFeatures().Can(ExcelPreflightCapability.ExportPdfReport));
            using var saved = new MemoryStream();
            document.Save(saved);
            saved.Position = 0;
            using var reopened = ExcelDocument.Load(saved);
            var reopenedReport = reopened.Sheets[1];
            Assert.All(reopenedReport.InspectFormulas().Formulas, formula => Assert.True(formula.IsDirty));
            Assert.Equal(2, reopened.Calculate());
            AssertFormulaCache(reopenedReport, 1, 1, "6");
            Assert.All(reopenedReport.InspectFormulas().Formulas, formula => Assert.False(formula.IsDirty));
            reopened.SetNamedRange("Chosen", "Data!A2", save: false);
            Assert.True(reopenedReport.InspectFormulas().Formulas.Single(formula => formula.CellReference == "B1").IsDirty);
            Assert.Equal(2, reopened.Calculate());
            AssertFormulaCache(reopenedReport, 1, 2, "6");
            Assert.True(reopened.RemoveNamedRange("cHoSeN", save: false));
            Assert.True(reopenedReport.InspectFormulas().Formulas.Single(formula => formula.CellReference == "B1").IsDirty);
            Assert.False(reopened.InspectFeatures().Can(ExcelPreflightCapability.UseCachedFormulaValues));
        }

        [Fact]
        public void FormulaEvaluator_NamedArraySpillsRefreshTheirShape() {
            using var document = ExcelDocument.Create();
            var sheet = document.AddSheet("Data");
            sheet.Cell(1, 1).Value(2d);
            document.SetNamedFormula("Series", "SEQUENCE(Data!$A$1,2)", save: false);
            sheet.Cell(1, 3).Formula("SUM(Series)");
            sheet.SetDynamicArrayFormula("D1", "Series");
            Assert.Equal(2, document.Calculate());
            AssertFormulaCache(sheet, 1, 3, "10");
            Assert.Equal(4d, sheet.Cell(2, 5).GetValue().Value);
            sheet.Cell(1, 1).Value(3d);
            Assert.Equal(2, document.Calculate());
            AssertFormulaCache(sheet, 1, 3, "21");
            Assert.Equal(6d, sheet.Cell(3, 5).GetValue().Value);
            sheet.Cell(1, 1).Value(1d);
            Assert.Equal(2, document.Calculate());
            AssertFormulaCache(sheet, 1, 3, "3");
            Assert.Null(sheet.Cell(3, 5).GetValue().Value);
        }

        [Fact]
        public void FormulaEvaluator_CyclicNamedExpressionsStayUncalculatedWithoutBlockingOtherCells() {
            using var document = ExcelDocument.Create();
            var sheet = document.AddSheet("Names");
            AddFormulaName(document, "CycleLeft", "CycleRight+1");
            AddFormulaName(document, "CycleRight", "CycleLeft+1");
            sheet.Cell(1, 1).Value(42d);
            sheet.Cell(1, 1).Formula("CycleLeft");
            sheet.Cell(2, 1).Formula("2+5");
            Assert.Equal(1, document.Calculate());
            AssertFormulaCache(sheet, 1, 1, "42");
            AssertFormulaCache(sheet, 2, 1, "7");
            Assert.False(sheet.InspectFormulas().Formulas.Single(formula => formula.CellReference == "A1").IsSupportedByOfficeIMO);
        }

        private static void AddFormulaName(ExcelDocument document, string name, string formula, uint? localSheet = null) =>
            document.SetNamedFormula(name, formula, localSheet.HasValue ? document.Sheets[(int)localSheet.Value] : null, save: false);
    }
}
