using OfficeIMO.Reporting.Model;
using TokenKind = OfficeIMO.Reporting.Crystal.CrystalFormulaTokens.TokenKind;

namespace OfficeIMO.Reporting.Crystal;

/// <summary>Recognizes the qualified character-count loop after native compilation validates its syntax and bindings.</summary>
internal sealed class CrystalCharacterCountPattern {
    private readonly CrystalFormulaTokens _tokens;
    private CrystalFormulaTokens.Token _current;

    private CrystalCharacterCountPattern(string name, string source) {
        _tokens = new CrystalFormulaTokens(source, name);
        _current = _tokens.Read();
    }

    internal static ReportExpressionDefinition.CharacterCount? Match(string name, string source, string field) =>
        new CrystalCharacterCountPattern(name, source).ReadCount(field);

    private ReportExpressionDefinition.CharacterCount? ReadCount(string field) {
        if (!BeginLocal(out string index) || !EndZeroLocal() ||
            !BeginLocal(out string count) || !EndZeroLocal() ||
            !BeginLocal(out string length) || !Take(":=") || !Take("Length") || !Take("(") ||
            !TakeField(field) || !Take(")") || !Take(";")) return null;

        if (!Take("For") || !Take(index) || !Take(":=") || !TakeInteger("1") ||
            !Take("To") || !Take(length) || (Take("Step") && !TakeInteger("1")) ||
            !Take("Do") || !Take("(") || !Take("If") || !Take("(") ||
            !TakeField(field) || !Take("[") || !Take(index) || !Take("]") || !Take("=")) return null;

        if (_current.Kind != TokenKind.String || _current.Text.Length != 1) return null;
        char character = _current.Text[0];
        if (char.IsSurrogate(character) || char.IsControl(character) || character is '\uFFFE' or '\uFFFF') return null;
        Advance();
        if (!Take(")") || !Take("Then") || !Take("(") || !Take(count) || !Take(":=") ||
            !Take(count) || !Take("+") || !TakeInteger("1") || !EndBlock()) return null;

        if (Take("Else")) {
            if (!Take("(")) return null;
            if (!Take(")") && (!Take(count) || !Take(":=") || !Take(count) || !EndBlock())) return null;
        }

        return EndBlock() && Take(";") && Take(count) && _current.Kind == TokenKind.End
            ? new ReportExpressionDefinition.CharacterCount(field, character, CrystalLocalNumberFormula.MaximumLoopChecks - 1)
            : null;
    }

    private bool BeginLocal(out string name) {
        name = string.Empty;
        if (!Take("Local") || !Take("NumberVar") || _current.Kind != TokenKind.Word) return false;
        name = _current.Text;
        Advance();
        return true;
    }

    private bool EndZeroLocal() => (!Take(":=") || TakeInteger("0")) && Take(";");

    private bool EndBlock() {
        Take(";");
        return Take(")");
    }

    private bool Take(string text) => (_current.Kind is TokenKind.Word or TokenKind.Symbol) &&
        TakeText(text, StringComparison.OrdinalIgnoreCase);

    private bool TakeField(string name) => _current.Kind == TokenKind.Field && TakeText(name, StringComparison.Ordinal);

    private bool TakeInteger(string value) => _current.Kind == TokenKind.Integer && TakeText(value, StringComparison.Ordinal);

    private bool TakeText(string text, StringComparison comparison) {
        if (!string.Equals(_current.Text, text, comparison)) return false;
        Advance();
        return true;
    }

    private void Advance() => _current = _tokens.Read();
}
