using Token = OfficeIMO.Reporting.Crystal.CrystalFormulaTokens.Token;
using TokenKind = OfficeIMO.Reporting.Crystal.CrystalFormulaTokens.TokenKind;

namespace OfficeIMO.Reporting.Crystal;

internal sealed partial class CrystalReportProgram {
    /// <summary>Binds a Basic global numeric increment or reset as a print-only calculation.</summary>
    private void ReadBasicPrintCounter(int ordinal, string name, string source, CrystalSavedFieldType type, int dependencyCount,
        CrystalRecordReader attributes) {
        Require(_declaredVariables is null && type == CrystalSavedFieldType.Number && dependencyCount == 0
            && attributes.Matches([0, 0, 0, 0, 0, 0, 1, 0, 0, 0, 0, 0, 1, 0, 0, 1, 0, 0, 0]),
            "Basic print counter attributes");
        var tokens = new CrystalFormulaTokens(source, name, basicSyntax: true);
        Require(IsWord(ReadPastSeparators(tokens.Read()), "WhilePrintingRecords")
            && IsWord(ReadStatementStart(), "Global"), "Basic print counter phase and scope");
        var variable = tokens.Read();
        Require(variable.Kind == TokenKind.Word && !CrystalFormulaTokens.IsReservedVariableWord(variable.Text)
            && !IsWord(variable, "Formula") && !IsWord(variable, "As") && !IsWord(variable, "Number")
            && IsWord(tokens.Read(), "As") && IsWord(tokens.Read(), "Number"), "Basic print counter declaration");
        Require(IsWord(ReadStatementStart(), variable.Text) && tokens.Read() is { Kind: TokenKind.Symbol, Text: "=" },
            "Basic print counter assignment");
        var operand = tokens.Read();
        Require(operand is { Kind: TokenKind.Integer, Text: "0" }
            || (IsWord(operand, variable.Text) && tokens.Read() is { Kind: TokenKind.Symbol, Text: "+" }
                && tokens.Read() is { Kind: TokenKind.Integer, Text: "1" }), "Basic print counter assignment");
        Require(IsWord(ReadStatementStart(), "Formula") && tokens.Read() is { Kind: TokenKind.Symbol, Text: "=" }
            && IsWord(tokens.Read(), variable.Text) && ReadPastSeparators(tokens.Read()).Kind == TokenKind.End,
            "Basic print counter result");
        _basicPrintVariables.Add(variable.Text);
        _computedFields.Add(ordinal, new CrystalComputedField(name, type, null,
            "The Basic global counter requires qualified print-time evaluation."));

        Token ReadStatementStart() {
            var separator = tokens.Read();
            Require(separator.Kind == TokenKind.Separator, "Basic print counter statement boundary");
            return ReadPastSeparators(separator);
        }

        Token ReadPastSeparators(Token token) {
            while (token.Kind == TokenKind.Separator) token = tokens.Read();
            return token;
        }
    }
}
