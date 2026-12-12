using TokenKind = OfficeIMO.Reporting.Crystal.CrystalFormulaTokens.TokenKind;

namespace OfficeIMO.Reporting.Crystal;

internal sealed partial class CrystalReportProgram {
    private readonly HashSet<string> _textTemporaries = new(StringComparer.OrdinalIgnoreCase);

    // Recognize a terminating zero-padding loop followed by an indexed text projection.
    // The string is assigned before every use. No statement or mutable variable escapes this expression.
    private void ReadPaddedIntegerText(int ordinal, string name, string source,
        (string Name, int Pool, int Index)[] references, CrystalRecordReader metadata,
        CrystalRecordReader formula, CrystalFormulaTokens tokens) {
        const string feature = "Padded integer text formula";
        Require(_declaredVariables is null && references.Length == 1
            && metadata.Matches([11, 0, 10, 0, 0, 0, 1, 0, 0, 0, 0, 20])
            && formula.Matches([0, 0, 1, .. new byte[9], 1, .. new byte[6]]), feature);
        var field = Resolve(references[0]);
        Require(field.Type is CrystalSavedFieldType.Int16 or CrystalSavedFieldType.Int32, feature);
        var variable = tokens.Read();
        Require(variable.Kind == TokenKind.Word && !CrystalFormulaTokens.IsReservedVariableWord(variable.Text)
            && _textTemporaries.Add(variable.Text), feature);
        Expect(TokenKind.Symbol, ":=");
        Expect(TokenKind.Word, "ToText");
        Expect(TokenKind.Symbol, "(");
        Expect(TokenKind.Field, field.Name);
        Expect(TokenKind.Symbol, ",");
        Expect(TokenKind.String, "#");
        Expect(TokenKind.Symbol, ")");
        Expect(TokenKind.Symbol, ";");
        Expect(TokenKind.Word, "While");
        Expect(TokenKind.Symbol, "(");
        Expect(TokenKind.Word, "Length");
        Expect(TokenKind.Symbol, "(");
        Expect(TokenKind.Word, variable.Text);
        Expect(TokenKind.Symbol, ")");
        Expect(TokenKind.Symbol, "<");
        Expect(TokenKind.Integer, "4");
        Expect(TokenKind.Symbol, ")");
        Expect(TokenKind.Word, "Do");
        Expect(TokenKind.Word, variable.Text);
        Expect(TokenKind.Symbol, ":=");
        Expect(TokenKind.String, "0");
        Expect(TokenKind.Symbol, "+");
        Expect(TokenKind.Word, variable.Text);
        Expect(TokenKind.Symbol, ";");
        for (int index = 1; index <= 4; index++) {
            if (index > 1) Expect(TokenKind.Symbol, "+");
            if (index == 3) {
                Expect(TokenKind.String, ":");
                Expect(TokenKind.Symbol, "+");
            }
            Expect(TokenKind.Word, variable.Text);
            Expect(TokenKind.Symbol, "[");
            Expect(TokenKind.Integer, index.ToString(System.Globalization.CultureInfo.InvariantCulture));
            Expect(TokenKind.Symbol, "]");
        }
        var end = tokens.Read();
        if (end is { Kind: TokenKind.Symbol, Text: ";" }) end = tokens.Read();
        Require(end.Kind == TokenKind.End, feature);

        var result = new CrystalDeclarativeFormula.Operand(CrystalSavedFieldType.String, true, (scope, token) => {
            token.ThrowIfCancellationRequested();
            if (scope.CurrentRecordField(field.Name) is not { } number) return null;
            // Keep the first four characters even when the input is longer. This is text, not a time conversion.
            string digits = ((IFormattable)number).ToString("0", scope.Culture).PadLeft(4, '0');
            return digits.Substring(0, 2) + ":" + digits.Substring(2, 2);
        });
        _computedFields.Add(ordinal, new CrystalComputedField(name, CrystalSavedFieldType.String, new CrystalDeclarativeFormula(source, result)));

        void Expect(TokenKind kind, string text) {
            var next = tokens.Read();
            Require(next.Kind == kind && (kind == TokenKind.Word ? IsWord(next, text) : next.Text == text), feature);
        }
    }
}
