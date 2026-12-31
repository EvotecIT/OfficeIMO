using System.Globalization;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Theory]
        [InlineData("TextAscending", "SORT(A1:B3,1,1)")]
        [InlineData("TextDescending", "SORT(A1:B3,1,-1)")]
        [InlineData("BlankNumeric", "SORT(A1:B3,1,1)")]
        [InlineData("BlankNumericDescending", "SORT(A1:B3,1,-1)")]
        [InlineData("MixedKeys", "SORT(A1:B4,1,1)")]
        [InlineData("MixedDescending", "SORT(A1:B4,1,-1)")]
        [InlineData("MixedBoolean", "SORT(A1:B5,1,1)")]
        [InlineData("MixedBooleanDescending", "SORT(A1:B5,1,-1)")]
        [InlineData("BlankText", "SORT(A1:B3,1,1)")]
        [InlineData("BlankTextDescending", "SORT(A1:B3,1,-1)")]
        [InlineData("TextByColumns", "SORT(A1:C2,1,1,TRUE)")]
        [InlineData("MixedByColumnsDescending", "SORT(A1:E2,1,-1,TRUE)")]
        [InlineData("TextCaseTies", "SORT(A1:B3,1,1)")]
        [InlineData("DigitText", "SORT(A1:B5,1,1)")]
        [InlineData("NumericText", "SORT(A1:B5,1,1)")]
        [InlineData("PunctuationText", "SORT(A1:B5,1,1)")]
        public void ArraySort_MatchesExcelProducedCachesAfterNewCalculationAndReopen(string caseName, string formula) {
            string source = Path.Combine(AppDomain.CurrentDomain.BaseDirectory,
                "Documents", "ExcelFormulaCorpus", "sort-collation.xlsx");
            object?[,] input, expected;
            using (var excel = ExcelDocumentReader.Open(source)) {
                var sheet = excel.GetSheet(caseName);
                input = sheet.ReadRange("A1:E5");
                expected = sheet.ReadRange("G1:K5");
            }

            string path = Path.Combine(_directoryWithFiles, "SortCollation-" + caseName + ".xlsx");
            using (var document = ExcelDocument.Create(path)) {
                var sheet = document.AddSheet(caseName);
                for (int row = 0; row < input.GetLength(0); row++) {
                    for (int column = 0; column < input.GetLength(1); column++) {
                        switch (input[row, column]) {
                            case double number: sheet.Cell(row + 1, column + 1).Value(number); break;
                            case bool boolean: sheet.Cell(row + 1, column + 1).Value(boolean); break;
                            case string text: sheet.Cell(row + 1, column + 1).Value(text); break;
                            case null: break;
                            default: throw new InvalidOperationException("Unexpected Excel oracle input type.");
                        }
                    }
                }
                sheet.SetDynamicArrayFormula("G1", formula);
                Assert.Equal(1, document.Calculate());
                document.Save(new ExcelSaveOptions { ValidatePackage = true });
            }

            using var actualDocument = ExcelDocumentReader.Open(path);
            object?[,] actual = actualDocument.GetSheet(caseName).ReadRange("G1:K5");
            for (int row = 0; row < expected.GetLength(0); row++) {
                for (int column = 0; column < expected.GetLength(1); column++) {
                    Assert.True(Equals(expected[row, column], actual[row, column]),
                        $"{caseName} {(char)('G' + column)}{row + 1}: Excel={expected[row, column] ?? "<blank>"}; OfficeIMO={actual[row, column] ?? "<blank>"}");
                }
            }
        }

        // The Polish orders are those Excel 16.0 gave with the Polish regional format: signs, digits, letters, then accents,
        // then the places of hyphens and apostrophes.
        [Theory]
        [InlineData("pl-PL", "co-op;coop;co.op;c-oop;coop-;'coop;coops", "co.op;coop;coop-;co-op;c-oop;'coop;coops")]
        [InlineData("pl-PL", "AB100;AB-100;AB 100;X1;AB99;AB_100;X-1", "AB 100;AB_100;AB100;AB-100;AB99;X1;X-1")]
        [InlineData("pl-PL", "\u017b\u00f3ry;\u0141\u00f3d\u017a;Lw\u00f3w;zz;Zabrze;Lodz;\u0179r\u00f3d\u0142o;\u0142", "Lodz;Lw\u00f3w;\u0142;\u0141\u00f3d\u017a;Zabrze;zz;\u0179r\u00f3d\u0142o;\u017b\u00f3ry")]
        [InlineData("pl-PL", "c\u00f4t\u00e9;cotes;c\u00f4te;cote;d\u00ebf;d\u00e9f;p\u00each\u00e9;stra\u00dfe;strase", "cote;c\u00f4te;c\u00f4t\u00e9;cotes;d\u00e9f;d\u00ebf;p\u00each\u00e9;strase;stra\u00dfe")]
        [InlineData("en-US", "a-bc;ab-c;a1;ab;a b", "a b;a1;ab;ab-c;a-bc")]
        // Elsewhere the place of these letters isn't confirmed, and Czech sorts "ch" after "h". The order of a tilde and a ring isn't known.
        [InlineData("en-US", "b;a\u00e9", null)]
        [InlineData("cs-CZ", "chata;cihla", null)]
        [InlineData("cs-CZ", "cena;cihla", "cena;cihla")]
        [InlineData("pl-PL", "\u00e5;\u00e3", null)]
        [InlineData("pl-PL", "\u0434;\u0430", null)]
        public void ArraySort_OrdersTextInTheLanguageOfTheCulture(string culture, string texts, string? expected) {
            CultureInfo previous = CultureInfo.CurrentCulture;
            CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo(culture);
            try {
                using var document = ExcelDocument.Create();
                ExcelSheet sheet = document.AddSheet("Sort");
                string[] values = texts.Split(';');
                for (int row = 0; row < values.Length; row++) sheet.Cell(row + 1, 1).Value(values[row]);
                string range = "A1:A" + values.Length.ToString(CultureInfo.InvariantCulture);
                sheet.Cell(1, 2).Formula("TEXTJOIN(\";\",TRUE,SORT(" + range + "))");
                sheet.Cell(2, 2).Formula("TEXTJOIN(\";\",TRUE,SORTBY(" + range + "," + range + ",-1))");

                document.Calculate();
                sheet.TryGetCachedFormulaValue(1, 2, out string? ascending);
                sheet.TryGetCachedFormulaValue(2, 2, out string? descending);
                Assert.Equal(expected, ascending);
                Assert.Equal(expected == null ? null : string.Join(";", Enumerable.Reverse(expected.Split(';'))), descending);
            } finally {
                CultureInfo.CurrentCulture = previous;
            }
        }

        [Theory]
        [InlineData("SORT({\"New York\";\"Newark\";\"New Delhi\"})", "New Delhi;New York;Newark")]
        [InlineData("SORT({\"O'Neil\";\"Ortiz\";\"Olsen\";\"co-op\";\"coop\";\"cop\"})", "coop;co-op;cop;Olsen;O'Neil;Ortiz")]
        [InlineData("SORTBY({1;2;3},{\"North East\";\"North\";\"North (old)\"},-1)", "1;3;2")]
        [InlineData("SORTBY({1;2;3},{1;1;2},1,{\"a1\";\"a b\";\"c\"})", "2;1;3")]
        public void ArraySort_PlacesSignsBeforeLettersAndDigits(string formula, string expected) {
            using var document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Sort");
            sheet.Cell(1, 1).Formula("TEXTJOIN(\";\",TRUE," + formula + ")");

            Assert.Equal(1, document.Calculate());
            sheet.TryGetCachedFormulaValue(1, 1, out string? value);
            Assert.Equal(expected, value);
        }
    }
}
