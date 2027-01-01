using OfficeIMO.Reporting.Model;
using FieldType = OfficeIMO.Reporting.Crystal.CrystalSavedFieldType;
using TokenKind = OfficeIMO.Reporting.Crystal.CrystalFormulaTokens.TokenKind;

namespace OfficeIMO.Reporting.Crystal;

internal sealed partial class CrystalDeclarativeFormula {
    internal bool RequiresGridAlias { get; private init; }

    private sealed partial class Parser {
        internal bool UsesGridAlias { get; private set; }
        internal CrystalCrossTabBinding? Grid { get; init; }

        private Operand? ReadGridFunction(CrystalCrossTabBinding grid, int depth) {
            string word = _current.Text.ToUpperInvariant();
            string name = _name;
            Func<ReportCrossTabCell, int>? scalar = word switch {
                "CURRENTROWINDEX" => cell => cell.Row,
                "CURRENTCOLUMNINDEX" => cell => cell.Column,
                "CURRENTSUMMARYINDEX" => _ => 0, // A single bound summary.
                "GETNUMROWS" => cell => cell.RowCount,
                "GETNUMCOLUMNS" => cell => cell.ColumnCount,
                "GETNUMSUMMARIES" => cell => cell.SummaryCount,
                "GETNUMROWGROUPS" => _ => grid.Rows.Count,
                "GETNUMCOLUMNGROUPS" => _ => grid.Columns.Count,
                _ => null
            };
            if (scalar is not null) {
                Advance();
                return new Operand(FieldType.Number, false, (scope, _) => (double)scalar(Cell(scope)), IsInteger: true);
            }
            if (word is not ("GRIDVALUEAT" or "GETROWPATHINDEXOF" or "GETCOLUMNPATHINDEXOF" or
                "GETROWGROUPINDEXOF" or "GETCOLUMNGROUPINDEXOF" or "GRIDROWCOLUMNVALUE" or "GRIDLABELAT" or
                "GETTOTALVALUEFOR" or "GETINDEXOF")) return null;

            Advance();
            Expect(TokenKind.Symbol, "(");
            var arguments = ReadArguments(depth);
            Expect(TokenKind.Symbol, ")");
            if (word == "GRIDVALUEAT") {
                Signature(arguments, FieldType.Number, FieldType.Number, FieldType.Number);
                return Call(FieldType.Number, arguments, (values, scope, _) =>
                    Cell(scope).Value(Index(values[0]), Index(values[1]), Index(values[2])));
            }
            if (word is "GRIDROWCOLUMNVALUE" or "GRIDLABELAT" or "GETTOTALVALUEFOR" or "GETINDEXOF")
                return GridAlias(grid, word, arguments);

            bool rows = word is "GETROWPATHINDEXOF" or "GETROWGROUPINDEXOF";
            if (arguments.Length == 0)
                return new Operand(FieldType.Number, false, (scope, _) => (double)Cell(scope).TotalIndex(rows), IsInteger: true);
            if (word is "GETROWGROUPINDEXOF" or "GETCOLUMNGROUPINDEXOF") {
                Signature(arguments, FieldType.Number);
                return Call(FieldType.Number, arguments, (values, scope, _) =>
                    (double)Cell(scope).GroupIndex(rows, Index(values[0])), integer: true);
            }
            var key = rows ? grid.RowField.Type : grid.ColumnField.Type;
            var axis = (rows ? grid.Definition.RowAxes : grid.Definition.ColumnAxes)[0];
            Signature(arguments, key == FieldType.Int32 ? FieldType.Number : key);
            return Call(FieldType.Number, arguments, (values, scope, _) =>
                (double)Cell(scope).PathIndex(rows, values[0], axis, scope), integer: true);

            int Index(object value) => Integer(value, 0, int.MaxValue, name);
        }

        private Operand GridAlias(CrystalCrossTabBinding grid, string word, Operand[] arguments) {
            // Validate the literal against both the declared field and the placed axis.
            // User-defined aliases need an independent binding before they can be used.
            string? alias = (arguments.FirstOrDefault()?.Definition as ReportExpressionDefinition.Literal)?.Text;
            bool rows = alias == grid.RowField.Name;
            Require(alias is not null && rows != (alias == grid.ColumnField.Name), "The cross-tab axis name is missing or ambiguous.");
            UsesGridAlias = true;
            string name = _name;
            if (word == "GETTOTALVALUEFOR") {
                Signature(arguments, arguments.Length == 1 ? [FieldType.String] : [FieldType.String, FieldType.Number]);
                return Call(FieldType.Number, arguments, (values, scope, _) => {
                    var cell = Cell(scope);
                    int summary = values.Length == 1 ? 0 : Integer(values[1], 0, int.MaxValue, name);
                    return cell.Value(rows ? cell.TotalIndex(true) : cell.Row, rows ? cell.Column : cell.TotalIndex(false), summary);
                });
            }

            var axis = (rows ? grid.Rows : grid.Columns)[0];
            Require(axis.Grouping == ReportCrossTabGrouping.FieldValue && axis.Field.Type == FieldType.String,
                "This lookup requires an unformatted text group.");
            if (word == "GRIDROWCOLUMNVALUE") {
                Signature(arguments, FieldType.String);
                return Call(FieldType.String, arguments, (_, scope, _) => Cell(scope).CurrentLabel(rows));
            }
            if (word == "GRIDLABELAT") {
                Signature(arguments, FieldType.String, FieldType.Number);
                return Call(FieldType.String, arguments, (values, scope, _) =>
                    Cell(scope).Label(rows, Integer(values[1], 1, int.MaxValue, name)));
            }
            Signature(arguments, arguments.Length == 2 ? [FieldType.String, FieldType.String]
                : [FieldType.String, FieldType.String, FieldType.Number]);
            return Call(FieldType.Number, arguments, (values, scope, _) =>
                (double)Cell(scope).FindLabel(rows, (string)values[1],
                    values.Length == 2 ? 1 : Integer(values[2], 1, int.MaxValue, name), scope), integer: true);
        }

        private static ReportCrossTabCell Cell(ReportScope scope) => scope.GridCell ??
            throw new ReportException("CRYSTAL_PRINT_UNSUPPORTED", "Cross-tab", "The formula requires a cross-tab summary cell.");
    }
}
