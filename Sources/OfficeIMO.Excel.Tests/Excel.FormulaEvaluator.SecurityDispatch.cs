using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Theory]
        [InlineData("IFERROR", "SUM(UNKNOWN(A1))")]
        [InlineData("IFNA", "SUM(UNKNOWN(A1))")]
        [InlineData("MINA", "SUM(UNKNOWN(A1))")]
        [InlineData("MAXA", "SUM(UNKNOWN(A1))")]
        [InlineData("AVERAGEA", "SUM(UNKNOWN(A1))")]
        public void UnsupportedNestedFormulaDoesNotProduceAnInferredValue(string function, string leaf) {
            using var document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Bounds");
            string formula = leaf;
            for (int depth = 0; depth < 12; depth++)
                formula = function == "IFERROR" || function == "IFNA"
                    ? $"{function}({formula},0)"
                    : $"{function}({formula})";
            sheet.Cell(1, 2).Formula(formula);

            Assert.Equal(0, document.Calculate());
            Assert.False(sheet.TryGetCachedFormulaValue(1, 2, out _));
        }

        [Theory]
        [InlineData("IF")]
        [InlineData("IF_COMPARISON")]
        [InlineData("DATE")]
        [InlineData("DATEDIF")]
        [InlineData("TEXTBEFORE")]
        public void NestedConditionsAndDatesDoNotRetryUnsupportedSubtrees(string function) {
            using var document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Bounds");
            string formula = "SUM(UNKNOWN(A1))";
            for (int depth = 0; depth < 12; depth++)
                formula = function switch {
                    "IF" => $"IF({formula},1,0)",
                    "IF_COMPARISON" => $"IF({formula}=0,1,0)",
                    "DATE" => $"DATE({formula},1,1)",
                    "DATEDIF" => $"DATEDIF({formula},1,\"D\")",
                    _ => $"TEXTBEFORE(\"text\",\"e\",1,0,{formula})"
                };
            sheet.Cell(1, 2).Formula(formula);

            Assert.Equal(0, document.Calculate());
            Assert.False(sheet.TryGetCachedFormulaValue(1, 2, out _));
        }

        [Fact]
        public void NestedTextJoinBooleanPolicyKeepsTheCalculatedValue() {
            using var document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Bounds");
            string formula = "0";
            for (int depth = 0; depth < 12; depth++)
                formula = $"LEN(TEXTJOIN(\"\",{formula},\"x\"))";
            sheet.Cell(1, 1).Formula(formula);

            Assert.Equal(1, document.Calculate());
            Assert.True(sheet.TryGetCachedFormulaValue(1, 1, out string? cached));
            Assert.Equal("1", cached);
        }
    }
}
