using System.Globalization;
using OfficeIMO.Reporting.Model;
using static OfficeIMO.Reporting.Crystal.CrystalFormulaTokens.TokenKind;

namespace OfficeIMO.Reporting.Crystal;

internal sealed class CrystalNamedGroupFormula(string source, string field, string name) {
    private readonly CrystalFormulaTokens _tokens = new(source, name);

    internal static ReportDecimalInterval ReadInterval(string source, string field, string name) {
        var parser = new CrystalNamedGroupFormula(source, field, name);
        var interval = parser.ReadCondition();
        parser.Expect(End, string.Empty);
        return interval;
    }

    internal static void ValidateOrder(string source, string field, IReadOnlyList<ReportNamedCurrencyGroup> rules) {
        var parser = new CrystalNamedGroupFormula(source, field, "Group #1 Order");
        parser.Expect(Word, "if");
        parser.Expect(Word, "IsNull");
        parser.Expect(Symbol, "(");
        parser.Expect(Field, field);
        parser.Expect(Symbol, ")");
        parser.Expect(Word, "then");
        parser.Expect(Integer, "0");
        for (int i = 0; i < rules.Count; i++) {
            parser.Expect(Word, "else");
            parser.Expect(Word, "if");
            var interval = parser.ReadCondition();
            if (interval != rules[i].Interval) {
                throw new ReportException("CRYSTAL_DATA_UNSUPPORTED", "Group #1 Order",
                    "Named group order predicate differs from its stored condition.");
            }
            parser.Expect(Word, "then");
            parser.Expect(Symbol, "-");
            parser.Expect(Integer, (rules.Count + 1 - i).ToString(CultureInfo.InvariantCulture));
        }
        parser.Expect(Word, "else");
        parser.Expect(Integer, "0");
        parser.Expect(End, string.Empty);
    }

    private ReportDecimalInterval ReadCondition() {
        Expect(Field, field);
        var operation = _tokens.Read();
        if (operation.Kind == Word && operation.Text.Equals("in", StringComparison.OrdinalIgnoreCase)) {
            decimal lower = ReadCurrency();
            Expect(Word, "to");
            decimal upper = ReadCurrency();
            if (lower > upper) throw _tokens.Unsupported(operation.Offset, "The named group Currency interval is reversed.");
            return new ReportDecimalInterval(lower, true, upper, true);
        }
        if (operation.Kind != Symbol || operation.Text is not ("<" or "<=" or ">" or ">=" or "=")) {
            throw _tokens.Unsupported(operation.Offset, "The named group condition requires a Currency comparison or interval.");
        }
        decimal value = ReadCurrency();
        return operation.Text switch {
            "<" => new ReportDecimalInterval(null, false, value, false),
            "<=" => new ReportDecimalInterval(null, false, value, true),
            ">" => new ReportDecimalInterval(value, false, null, false),
            ">=" => new ReportDecimalInterval(value, true, null, false),
            _ => new ReportDecimalInterval(value, true, value, true)
        };
    }

    private decimal ReadCurrency() {
        var sign = _tokens.Read();
        bool negative = sign is { Kind: Symbol, Text: "-" };
        if (negative) Expect(Symbol, "$");
        else if (sign is not { Kind: Symbol, Text: "$" }) throw _tokens.Unsupported(sign.Offset, "A Currency literal is required.");
        var amount = _tokens.Read();
        int point = amount.Text.IndexOf('.');
        if (amount.Kind is not (Integer or CrystalFormulaTokens.TokenKind.Decimal) || amount.Text.Length > 20
            || (point >= 0 && amount.Text.Length - point - 1 > 4)
            || !decimal.TryParse(amount.Text, NumberStyles.AllowDecimalPoint, CultureInfo.InvariantCulture, out decimal value)) {
            throw _tokens.Unsupported(amount.Offset, "The named group Currency literal exceeds its supported precision.");
        }
        return negative ? -value : value;
    }

    private void Expect(CrystalFormulaTokens.TokenKind kind, string text) {
        var token = _tokens.Read();
        if (token.Kind != kind || !string.Equals(token.Text, text, kind == Word ? StringComparison.OrdinalIgnoreCase : StringComparison.Ordinal)) {
            throw _tokens.Unsupported(token.Offset, "The named group formula does not match the supported generated condition.");
        }
    }
}
