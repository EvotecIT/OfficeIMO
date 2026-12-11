using OfficeIMO.Spreadsheet;

namespace OfficeIMO.OpenDocument;

internal sealed partial class OdsFormulaParser {
    private bool _syntaxOnly;

    private OdsFormulaOperand ParseIf() {
        var condition = ParseComparison().RequireScalar();
        bool failed = condition.Kind == OdsFormulaValueKind.Error;
        bool chooseFirst = !_syntaxOnly && !failed && RequireNumber(condition) != 0;
        if (_current.Kind == OdsFormulaTokenKind.RightParenthesis) {
            Take();
            return Scalar(failed ? condition : OdsFormulaValue.Boolean(chooseFirst));
        }
        Expect(OdsFormulaTokenKind.Separator);
        var first = ParseBranch(chooseFirst);
        var second = Scalar(OdsFormulaValue.Boolean(false));
        if (_current.Kind == OdsFormulaTokenKind.Separator) {
            Take();
            second = ParseBranch(!failed && !chooseFirst);
        }
        Expect(OdsFormulaTokenKind.RightParenthesis);
        return failed ? Scalar(condition) : chooseFirst ? first : second;
    }

    private OdsFormulaOperand ParseBranch(bool selected) {
        // An explicitly empty slot supplies numeric zero. An absent branch defaults to a Boolean.
        if (_current.Kind is OdsFormulaTokenKind.Separator or OdsFormulaTokenKind.RightParenthesis) return Scalar(Number(0));
        bool previous = _syntaxOnly;
        _syntaxOnly |= !selected;
        try { return ParseComparison(); }
        finally { _syntaxOnly = previous; }
    }

    private OdsFormulaValue Logical(string name, IReadOnlyList<OdsFormulaOperand> arguments) {
        if (name == "NOT") return UnaryLogical(arguments);
        bool result = name == "AND";
        bool any = false;
        foreach (var argument in arguments) {
            foreach (var value in argument.Values) {
                if (argument.IsReference && (value.Kind == OdsFormulaValueKind.Text || value.Kind == OdsFormulaValueKind.Empty)) continue;
                bool truth = RequireNumber(value) != 0;
                result = name == "AND" ? result && truth : result || truth;
                any = true;
            }
        }
        return any ? OdsFormulaValue.Boolean(result) : OdsFormulaValue.Error(name + " requires a logical value.");
    }

    private OdsFormulaValue UnaryLogical(IReadOnlyList<OdsFormulaOperand> arguments) =>
        arguments.Count == 1 ? OdsFormulaValue.Boolean(RequireNumber(arguments[0].RequireScalar()) == 0)
            : OdsFormulaValue.Error("NOT expects one scalar argument.");

    private OdsFormulaValue DateFunction(string name, IReadOnlyList<OdsFormulaOperand> arguments) {
        if (arguments.Count != (name == "DATE" ? 3 : 1)) return OdsFormulaValue.Error("Wrong argument count for " + name + ".");
        double first = RequireNumber(arguments[0].RequireScalar());
        if (name == "DATE") {
            int year = checked((int)first);
            if (year < 100) return OdsFormulaValue.Error("Short or negative years are unsupported.");
            int month = checked((int)RequireNumber(arguments[1].RequireScalar()));
            int day = checked((int)RequireNumber(arguments[2].RequireScalar()));
            var date = new DateTime(year, 1, 1).AddMonths(checked(month - 1)).AddDays(day - 1D);
            return Number((date - _context.NullDate).TotalDays);
        }
        var value = _context.NullDate.AddDays(Math.Floor(first));
        return Number(name == "YEAR" ? value.Year : name == "MONTH" ? value.Month : value.Day);
    }

    private OdsFormulaOperand ResolveName(string name) {
        var table = OdfNamespaces.Table;
        var sheet = _context.GetSheet(_sheetName);
        foreach (var scope in new[] { sheet?.Element, _context.Document.SpreadsheetBody }) {
            var names = scope?.Element(table + "named-expressions");
            if (names == null) continue;
            foreach (var entry in names.Elements()) {
                _context.Step();
                if (!string.Equals((string?)entry.Attribute(table + "name"), name, StringComparison.OrdinalIgnoreCase)) continue;
                var address = (string?)entry.Attribute(table + "cell-range-address");
                if (entry.Name != table + "named-range" || address == null || address.Length > _context.Options.MaximumFormulaCharacters ||
                    !SpreadsheetRangeReference.TryParse(address, SpreadsheetAddressDialect.OpenDocument, out var range) ||
                    !AbsoluteCell(range!.Start) || !range.Start.IsSheetAbsolute ||
                    (range.End != null && !AbsoluteCell(range.End))) {
                    throw Error("Expected an absolute named range for '" + name + "'.");
                }
                return ResolveReference(address);
            }
        }
        throw Error("Unknown formula name '" + name + "'.");
    }

    private static bool AbsoluteCell(SpreadsheetCellReference cell) =>
        cell.IsCell && cell.IsColumnAbsolute && cell.IsRowAbsolute;
}
