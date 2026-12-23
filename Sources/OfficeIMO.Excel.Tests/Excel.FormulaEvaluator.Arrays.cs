using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Fact]
        public void Test_ArrayCalculation_MatchesIndependentExcelCachesAndReopens() {
            string source = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Documents", "ExcelFormulaCorpus", "bounded-arrays.xlsx");
            string path = Path.Combine(_directoryWithFiles, "BoundedArrays.xlsx");
            File.Copy(source, path);
            var expected = new Dictionary<string, object?[,]>();
            using (var reader = ExcelDocumentReader.Open(source)) {
                for (int i = 1; i <= 20; i++)
                    expected["Case" + i] = reader.GetSheet("Case" + i).ReadRange("G1:J4");
            }
            using (var document = ExcelDocument.Load(path)) {
                int declaredFormulaCount = document.InspectFormulas().Formulas.Count;
                Assert.Equal(declaredFormulaCount, document.Calculate());
                Assert.All(document.InspectFormulas().Formulas, formula => Assert.True(formula.IsSupportedByOfficeIMO));
                document.Save();
                Assert.Empty(document.ValidateDocument());
            }
            using var reopened = ExcelDocumentReader.Open(path);
            foreach (var item in expected) {
                var actual = reopened.GetSheet(item.Key).ReadRange("G1:J4");
                for (int r = 0; r < 4; r++) for (int c = 0; c < 4; c++) {
                    Assert.True(Equals(item.Value[r, c], actual[r, c]),
                        item.Key + " [" + r + "," + c + "] Excel=" + item.Value[r, c] + ", OfficeIMO=" + actual[r, c]);
                }
            }
        }

        [Theory]
        [InlineData("SEQUENCE(2,2)", "4")]
        [InlineData("SORT(SEQUENCE(2,2,4,-1),1)", "3")]
        [InlineData("FILTER(SEQUENCE(3,2),SEQUENCE(3)>1)", "6")]
        [InlineData("UNIQUE(SEQUENCE(2,2))", "4")]
        public void Test_ArrayCalculation_FixedRangeAndDependentTail(string formula, string expectedTail) {
            using var document = ExcelDocument.Create();
            var sheet = document.AddSheet("Arrays");
            // The dependency sorts before the array owner in the worksheet.
            sheet.Cell(1, 1).Formula("H3");
            sheet.SetArrayFormula("G2:H3", formula);
            Assert.Equal(2, document.Calculate());
            Assert.True(sheet.TryGetCachedFormulaValue(1, 1, out string? cached));
            Assert.Equal(expectedTail, cached);
        }

        // An omitted row count keeps its place, so SEQUENCE(,2) is one row of two columns.
        [Fact]
        public void Test_ArrayCalculation_SequenceWithOmittedRowsIsHorizontal() {
            using var document = ExcelDocument.Create();
            var sheet = document.AddSheet("Arrays");
            sheet.Cell(1, 1).Formula("H2");
            sheet.SetArrayFormula("G2:H2", "SEQUENCE(,2)");
            document.Calculate();
            Assert.True(sheet.TryGetCachedFormulaValue(1, 1, out string? cached));
            Assert.Equal("2", cached);
        }

        /// <summary>Excel's rules for an array formula entered in a range of another size than its result.</summary>
        [Theory]
        [InlineData("SEQUENCE(3,3)", "1", "2", "5")]
        [InlineData("SEQUENCE(1,2)", "1", "2", "2")]
        [InlineData("SEQUENCE(2)", "1", "1", "2")]
        [InlineData("SEQUENCE(1)", "1", "1", "1")]
        [InlineData("SEQUENCE(1,2)*{1;2;3}", "1", "2", "4")]
        [InlineData("MMULT({1,2},{3;4})", "11", "11", "11")]
        public void Test_ArrayCalculation_FitsTheRangeTheFormulaWasEnteredIn(string formula, string first, string right, string last) {
            using var document = ExcelDocument.Create();
            var sheet = document.AddSheet("Arrays");
            sheet.SetArrayFormula("G1:H2", formula);
            sheet.SetArrayFormula("J1:K4", "SEQUENCE(3,2)");
            Assert.Equal(2, document.Calculate());
            Assert.Equal(first, ReadText(1, 7));
            Assert.Equal(right, ReadText(1, 8));
            Assert.Equal(last, ReadText(2, 8));
            Assert.Equal("#N/A", ReadText(4, 11));

            string? ReadText(int row, int column) =>
                Convert.ToString(sheet.Cell(row, column).GetValue().Value, System.Globalization.CultureInfo.InvariantCulture);
        }

        [Fact]
        public void Test_ArrayCalculation_AnotherFormulaInRangeIsPreserved() {
            using var document = ExcelDocument.Create();
            var sheet = document.AddSheet("Arrays");
            sheet.SetArrayFormula("G1:H2", "SEQUENCE(2,2)");
            sheet.Cell(2, 8).Formula("99");
            Assert.Equal(1, document.Calculate());
            var formulas = sheet.InspectFormulas().Formulas;
            Assert.False(formulas.Single(f => f.CellReference == "G1").IsSupportedByOfficeIMO);
            Assert.Equal("99", formulas.Single(f => f.CellReference == "H2").CachedValue);
        }

        [Theory]
        [InlineData("SEQUENCE(100001)")]
        public void Test_ArrayCalculation_CellLimitDefersWithoutOutput(string formula) {
            using var document = ExcelDocument.Create();
            var sheet = document.AddSheet("Arrays");
            sheet.SetArrayFormula("G1:G2", formula);
            Assert.Equal(0, document.Calculate());
            Assert.Null(Assert.Single(sheet.InspectFormulas().Formulas).CachedValue);
        }

        [Fact]
        public void Test_ArrayCalculation_CircularTailReferenceUsesDependencyGuard() {
            using var document = ExcelDocument.Create();
            var sheet = document.AddSheet("Arrays");
            sheet.SetArrayFormula("G1:G2", "SEQUENCE(2,1,G2)");
            Assert.Equal(0, document.Calculate());
        }

        [Fact]
        public void Test_ArrayCalculation_AnchorReferenceIsScalarAndDoesNotWriteNeighbors() {
            string path = Path.Combine(_directoryWithFiles, "ArrayAnchorReference.xlsx");
            using (var document = ExcelDocument.Create(path)) {
                var sheet = document.AddSheet("Arrays");
                sheet.Cell(1, 1).Formula("G2");
                sheet.Cell(1, 2).Value("neighbor");
                sheet.SetArrayFormula("G2:H3", "SEQUENCE(2,2)");
                Assert.Equal(2, document.Calculate());
                document.Save();
            }
            using var reader = ExcelDocumentReader.Open(path);
            var values = reader.GetSheet("Arrays").ReadRange("A1:B2");
            Assert.Equal(1d, values[0, 0]);
            Assert.Equal("neighbor", values[0, 1]);
            Assert.Null(values[1, 0]);
            Assert.Null(values[1, 1]);
        }

        [Fact]
        public void Test_ArrayCalculation_TextLookingLikeNumberOrErrorRetainsItsType() {
            using var document = ExcelDocument.Create();
            var sheet = document.AddSheet("Arrays");
            sheet.Cell(1, 1).Value("12");
            sheet.Cell(2, 1).Value("#N/A");
            sheet.Cell(1, 2).Formula("ISNUMBER(A1)");
            sheet.Cell(2, 2).Formula("ISERROR(A2)");
            Assert.Equal(2, document.Calculate());
            Assert.All(sheet.InspectFormulas().Formulas, formula => Assert.Equal("0", formula.CachedValue));
        }

        [Theory]
        [InlineData(true)]
        [InlineData(false)]
        public void Test_ArrayCalculation_UnsupportedFormulaCacheIsNotSortKey(bool cachedAsText) {
            using var document = ExcelDocument.Create();
            var sheet = document.AddSheet("Arrays");
            sheet.Cell(1, 1).Formula("UNSUPPORTED()");
            sheet.Cell(2, 1).Formula("UNSUPPORTED()");
            var cells = ExcelWorksheetScan.Cells(sheet.GetOrCreateSheetData()).ToArray();
            foreach (var cell in cells) {
                cell.ValueText = cell.Reference == "A1" ? "12" : "2";
                cell.ValueType = cachedAsText ? ExcelCellValueType.String : ExcelCellValueType.Number;
            }
            Assert.Equal(2, cells.Length);
            sheet.SetArrayFormula("G1:G2", "SORT(A1:A2)");
            Assert.Equal(0, document.Calculate());
        }

        [Theory]
        [InlineData(false)]
        [InlineData(true)]
        public void Test_ArrayCalculation_DerivedUnsupportedFormulaCacheIsNotSortKey(bool crossSheet) {
            using var document = ExcelDocument.Create();
            var source = document.AddSheet(crossSheet ? "Inputs" : "Sort");
            source.Cell(1, 1).Formula("UNSUPPORTED()");
            var sheet = crossSheet ? document.AddSheet("Sort") : source;
            sheet.Cell(1, 2).Formula(crossSheet ? "Inputs!A1+1" : "A1+1");
            sheet.Cell(2, 2).Value(2d);
            var cachedSource = source.TryGetExistingCell(1, 1)!;
            cachedSource.ValueText = "12";
            cachedSource.ValueType = ExcelCellValueType.Number;
            sheet.SetArrayFormula("G1:G2", "SORT(B1:B2)");

            Assert.Equal(1, document.Calculate());
            var formulas = sheet.InspectFormulas().Formulas;
            Assert.Equal("13", formulas.Single(formula => formula.CellReference == "B1").CachedValue);
            Assert.Null(formulas.Single(formula => formula.CellReference == "G1").CachedValue);
        }

        [Fact]
        public void Test_ArrayCalculation_ComparedUnsupportedFormulaCacheIsNotSortKey() {
            using var document = ExcelDocument.Create();
            var sheet = document.AddSheet("Sort");
            sheet.Cell(1, 1).Formula("UNSUPPORTED()");
            sheet.Cell(2, 1).Value(2d);
            var cachedSource = sheet.TryGetExistingCell(1, 1)!;
            cachedSource.ValueText = "12";
            cachedSource.ValueType = ExcelCellValueType.Number;
            sheet.SetArrayFormula("G1:G2", "SORT(A1:A2>5)");

            Assert.Equal(0, document.Calculate());
            Assert.Null(sheet.InspectFormulas().Formulas.Single(formula => formula.CellReference == "G1").CachedValue);
        }

        [Theory]
        [InlineData(false)]
        [InlineData(true)]
        public void Test_ArrayCalculation_SpillChildFromUnsupportedFormulaCacheIsNotSortKey(bool dynamicSpill) {
            using var document = ExcelDocument.Create();
            var sheet = document.AddSheet("Sort");
            sheet.Cell(1, 1).Formula("UNSUPPORTED()");
            var cachedSource = sheet.TryGetExistingCell(1, 1)!;
            cachedSource.ValueText = "12";
            cachedSource.ValueType = ExcelCellValueType.Number;
            if (dynamicSpill)
                sheet.SetDynamicArrayFormula("D1", "SEQUENCE(2,1,A1+1)");
            else
                sheet.SetArrayFormula("D1:D2", "SEQUENCE(2,1,A1+1)");
            sheet.SetArrayFormula("G1:G2", "SORT(D2:D3)");

            Assert.Equal(1, document.Calculate());
            Assert.Null(sheet.InspectFormulas().Formulas.Single(formula => formula.CellReference == "G1").CachedValue);
        }

        [Fact]
        public void Test_ArrayCalculation_UnsupportedFormulaErrorLookingTextReopensAsText() {
            string path = Path.Combine(_directoryWithFiles, "ArrayTextCache.xlsx");
            using (var document = ExcelDocument.Create(path)) {
                var sheet = document.AddSheet("Arrays");
                sheet.Cell(1, 1).Formula("UNSUPPORTED()");
                var cell = sheet.TryGetExistingCell(1, 1)!;
                cell.ValueText = "#N/A";
                cell.ValueType = ExcelCellValueType.String;
                sheet.SetArrayFormula("G1:G1", "FILTER(A1:A1,TRUE)");
                Assert.Equal(1, document.Calculate());
                document.Save();
            }
            using var reopened = DocumentFormat.OpenXml.Packaging.SpreadsheetDocument.Open(path, false);
            var output = reopened.WorkbookPart!.WorksheetParts.Single().Worksheet.Descendants<DocumentFormat.OpenXml.Spreadsheet.Cell>().Single(cell => cell.CellReference == "G1");
            Assert.Equal(DocumentFormat.OpenXml.Spreadsheet.CellValues.String, output.DataType!.Value);
            Assert.Equal("#N/A", output.CellValue!.Text);
        }

        [Fact]
        public void Test_ArrayCalculation_SmallNonzeroComparisonIsNotEqualToZero() {
            using var document = ExcelDocument.Create();
            var sheet = document.AddSheet("Arrays");
            sheet.Cell(1, 1).Value(5e-8);
            sheet.Cell(2, 1).Value(-5e-8);
            sheet.SetArrayFormula("G1:G1", "FILTER(A1:A2,A1:A2>0,\"empty\")");
            sheet.Cell(1, 8).Formula("A1=0");
            Assert.Equal(2, document.Calculate());
            Assert.True(sheet.TryGetCachedFormulaValue(1, 7, out string? cached));
            Assert.Equal(5e-8, double.Parse(cached!, System.Globalization.CultureInfo.InvariantCulture));
            Assert.True(sheet.TryGetCachedFormulaValue(1, 8, out string? comparison));
            Assert.Equal("0", comparison);
        }

        [Fact]
        public void Test_ArrayCalculation_DeepDependencyChainFitsSmallCallerStackSafely() {
            Exception? failure = null;
            var thread = new System.Threading.Thread(() => {
                try {
                    using var document = ExcelDocument.Create();
                    document.Calculation.MaxDependencyDepth = 320;
                    var sheet = document.AddSheet("Arrays");
                    for (int i = 0; i < 150; i++) {
                        int row = 1 + i * 2;
                        string start = i == 149 ? "1" : "G" + (row + 2) + "+1";
                        sheet.SetArrayFormula("G" + row + ":G" + (row + 1), "SEQUENCE(2,1," + start + ")");
                    }
                    sheet.Cell(1, 8).Formula("42");
                    Assert.InRange(document.Calculate(), 1, 151);
                    Assert.True(sheet.TryGetCachedFormulaValue(1, 8, out string? cached));
                    Assert.Equal("42", cached);
                } catch (Exception exception) { failure = exception; }
            }, 1024 * 1024);
            thread.Start();
            Assert.True(thread.Join(TimeSpan.FromSeconds(30)), "Array dependency calculation did not finish.");
            Assert.Null(failure);
        }

        [Theory]
        [InlineData("SEQUENCE(1048577)")]
        [InlineData("SEQUENCE(1,16385)")]
        public void Test_ArrayCalculation_OutsideWorksheetExtentStaysDeferred(string formula) {
            using var document = ExcelDocument.Create();
            var sheet = document.AddSheet("Arrays");
            sheet.SetArrayFormula("G1:G1", formula);
            Assert.Equal(0, document.Calculate());
        }

        [Fact]
        public void Test_ArrayCalculation_AtCellBudgetPublishesFinalCell() {
            using var document = ExcelDocument.Create();
            var sheet = document.AddSheet("Arrays");
            sheet.SetArrayFormula("G1:G100000", "SEQUENCE(100000)");
            Assert.Equal(1, document.Calculate());
            Assert.Equal(100000d, sheet.Cell(100000, 7).GetValue().Value);
        }

        [Fact]
        public void Test_ArrayCalculation_NumberNeverEqualsText() {
            using var document = ExcelDocument.Create();
            var sheet = document.AddSheet("Arrays");
            sheet.Cell(1, 1).Value(1d);
            sheet.SetArrayFormula("H1:H1", "FILTER(A1:A1,A1:A1=\"1\",\"none\")");
            Assert.Equal(1, document.Calculate());
            Assert.True(sheet.TryGetCachedFormulaValue(1, 8, out string? cached));
            Assert.Equal("none", cached);
        }

        [Fact]
        public void Test_ArrayCalculation_BlankMaskCellIsFalse() {
            using var document = ExcelDocument.Create();
            var sheet = document.AddSheet("Arrays");
            sheet.Cell(1, 1).Value(2d);
            sheet.Cell(2, 1).Value(3d);
            sheet.Cell(1, 4).Value(true);
            sheet.SetArrayFormula("G1:G1", "FILTER(A1:A2,D1:D2)");
            Assert.Equal(1, document.Calculate());
            Assert.True(sheet.TryGetCachedFormulaValue(1, 7, out string? cached));
            Assert.Equal("2", cached);
        }

        [Fact]
        public void Test_ArrayCalculation_MergedOutputRangeStaysDeferred() {
            using var document = ExcelDocument.Create();
            var sheet = document.AddSheet("Arrays");
            sheet.SetArrayFormula("G1:H2", "SEQUENCE(2,2)");
            using ExcelDocument merged = SdkPackageSnapshot.EditAndLoad(document, package =>
                package.WorkbookPart!.WorksheetParts.Single().Worksheet.AppendChild(
                    new DocumentFormat.OpenXml.Spreadsheet.MergeCells(
                        new DocumentFormat.OpenXml.Spreadsheet.MergeCell { Reference = "G1:H1" })));
            Assert.Equal(0, merged.Calculate());
        }

        [Fact]
        public void Test_ArrayCalculation_FunctionCatalogReservesArrayNamesAndBlockedSpillsKeepNeighbors() {
            using var document = ExcelDocument.Create();
            foreach (string function in new[] { "SEQUENCE", "FILTER", "SORT", "UNIQUE" }) {
                Assert.Contains(function, ExcelFormulaCapabilities.Current.SupportedFunctions);
                Assert.Throws<ArgumentException>(() => document.Calculation.RegisterCustomFunction(function,
                    (context, arguments) => ExcelFormulaValue.FromNumber(1)));
            }
            var sheet = document.AddSheet("Arrays");
            sheet.Cell(1, 1).Formula("SEQUENCE(2)");
            sheet.Cell(2, 1).Value("neighbor");
            document.Calculate();
            using var saved = ExcelDocument.Load(new System.IO.MemoryStream(document.ToBytes()));
            Assert.True(saved.Sheets[0].TryGetCachedFormulaValue(1, 1, out var error));
            Assert.Equal("#SPILL!", error);
            Assert.Equal("neighbor", saved.Sheets[0].Cell(2, 1).GetValue().Value);
        }

        [Theory]
        [InlineData("é", "a")]
        // Excel's saved punctuation oracle orders "ab" before "a-b"; ordinal ordering reverses them.
        [InlineData("a-b", "ab")]
        public void Test_ArrayCalculation_UnqualifiedTextSortStaysDeferred(string first, string second) {
            using var document = ExcelDocument.Create();
            var sheet = document.AddSheet("Arrays");
            sheet.Cell(1, 1).Value(first);
            sheet.Cell(2, 1).Value(second);
            sheet.SetArrayFormula("G1:G2", "SORT(A1:A2)");
            Assert.Equal(0, document.Calculate());
        }
    }
}
