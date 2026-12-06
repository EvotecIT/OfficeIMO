using TokenKind = OfficeIMO.Reporting.Crystal.CrystalFormulaTokens.TokenKind;

namespace OfficeIMO.Reporting.Crystal;

internal sealed partial class CrystalDeclarativeFormula {
    internal readonly record struct PrintNumberCapture(string Reference, string Temporary, string ResetVariable);

    private sealed partial class Parser {
        private Operand ReadNumberCapture() {
            Require(_bindNumberCapture is not null, "A number capture requires a qualified print-pass formula.");
            string temporary = Read(TokenKind.Word);
            Require(!CrystalFormulaTokens.IsReservedVariableWord(temporary), "A reserved word cannot be declared as a variable.");
            Expect(TokenKind.Symbol, ":=");
            string reference = Read(TokenKind.Field);
            var value = ResolveReference(reference);
            Require(value.Type == CrystalSavedFieldType.Number, "The captured formula must return a Number.");
            Expect(TokenKind.Symbol, ";");
            Expect(TokenKind.Word, "Global");
            Expect(TokenKind.Word, "NumberVar");
            string resetVariable = Read(TokenKind.Word);
            Expect(TokenKind.Symbol, ":=");
            Expect(TokenKind.Integer, "0");
            Expect(TokenKind.Symbol, ";");
            Expect(TokenKind.Word, temporary);
            Take(TokenKind.Symbol, ";");
            Expect(TokenKind.Symbol, ")");
            _bindNumberCapture!(new PrintNumberCapture(reference, temporary, resetVariable));

            // The binder proves that print-time code can only read the cached record value
            // and the freshly assigned temporary. Replaying a page therefore has no variable effects.
            return value with { PrintUsage = value.PrintUsage | PrintFields.NumberCapture, Depth = value.Depth + 1, Definition = null };
        }
    }
}
