using System.Globalization;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private readonly record struct FormulaDatabaseCondition(int Field, FormulaCriteria Criterion, string? Expression,
            int Row, int Column, bool? Logical = null);

        private bool TryReadDatabaseCriteria(FormulaDatabaseRange range, Dictionary<string, int> headers,
            out List<FormulaDatabaseCondition>[] conditions) {
            conditions = new List<FormulaDatabaseCondition>[range.RowCount - 1];
            var fields = new int[range.ColumnCount];
            for (int column = range.Left; column <= range.Right; column++) {
                FormulaArgumentValue header = ResolveFormulaDependency(range.Sheet, range.Top, column);
                if (!IsEvaluatedDatabaseOperand(header)) return false;
                if (header.Text is string name && !header.IsError && headers.TryGetValue(name, out int field))
                    fields[column - range.Left] = field;
            }
            for (int row = range.Top + 1; row <= range.Bottom; row++) {
                var and = new List<FormulaDatabaseCondition>();
                for (int column = range.Left; column <= range.Right; column++) {
                    int field = fields[column - range.Left];
                    string? expression = field == 0 ? range.Sheet.GetFormulaText(row, column) : null;
                    if (expression != null) {
                        and.Add(new FormulaDatabaseCondition(0, default, expression, row, column));
                        continue;
                    }
                    FormulaArgumentValue operand = ResolveFormulaDependency(range.Sheet, row, column);
                    if (!IsEvaluatedDatabaseOperand(operand)) return false;
                    if (!operand.HasValue) continue;
                    and.Add(operand.IsBoolean
                        ? new FormulaDatabaseCondition(field, default, null, row, column, operand.Number.GetValueOrDefault() != 0)
                        : new FormulaDatabaseCondition(field, CreateDatabaseCriterion(operand), null, row, column));
                }
                conditions[row - range.Top - 1] = and;
            }
            return true;
        }

        private static FormulaCriteria CreateDatabaseCriterion(FormulaArgumentValue value) {
            if (value.IsError) return new FormulaCriteria("=", string.Empty, null, value.ErrorCode);
            string text = FormulaValueToText(value);
            string operation = "=";
            int length = text.StartsWith(">=", StringComparison.Ordinal) || text.StartsWith("<=", StringComparison.Ordinal)
                || text.StartsWith("<>", StringComparison.Ordinal) ? 2 : text.Length > 0 && text[0] is '=' or '>' or '<' ? 1 : 0;
            if (length > 0) {
                operation = text.Substring(0, length);
                text = text.Substring(length);
            }
            double? number = OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture,
                out double numeric) ? numeric : null;
            // Excel enables tilde escaping in database patterns that contain a wildcard.
            // A plain criterion preserves every tilde, including adjacent ones.
            if (text.IndexOf('~') >= 0 && text.IndexOf('*') < 0 && text.IndexOf('?') < 0)
                text = text.Replace("~", "~~");
            if (length == 0 && !number.HasValue && text.Length != 0) text += "*";
            return new FormulaCriteria(operation, text, number);
        }

        private bool TryMatchDatabaseRow(FormulaDatabaseRange database, int row, List<FormulaDatabaseCondition>[] conditions,
            ExcelSheet criteriaSheet, out bool result) {
            result = false;
            foreach (var and in conditions) {
                bool matches = true;
                foreach (FormulaDatabaseCondition condition in and) {
                    if (condition.Expression is string formula) {
                        int target = condition.Row + row - database.Top - 1;
                        if (target > ExcelA1.MaxRows) return false;
                        string translated = criteriaSheet.TranslateCopiedFormula(formula, condition.Row, condition.Column,
                            target, condition.Column, transpose: false);
                        if (!criteriaSheet.TryResolveFormulaArgument(translated, out FormulaArgumentValue computed)
                            || !IsEvaluatedDatabaseOperand(computed)) return false;
                        matches = computed.IsBoolean && computed.Number.GetValueOrDefault() != 0;
                    } else if (condition.Field != 0) {
                        FormulaArgumentValue field = ResolveFormulaDependency(database.Sheet, row, condition.Field);
                        if (!IsEvaluatedDatabaseOperand(field)) return false;
                        matches = condition.Logical is bool logical
                            ? field.IsBoolean && (field.Number.GetValueOrDefault() != 0) == logical
                            : MatchesDatabaseCriterion(field, condition.Criterion);
                    } else {
                        matches = false;
                    }
                    if (!matches) break;
                }
                if (matches) { result = true; break; }
            }
            return true;
        }

        private static bool MatchesDatabaseCriterion(FormulaArgumentValue value, FormulaCriteria criterion) {
            if (criterion.ErrorCode == null && criterion.Text.Length == 0) {
                if (criterion.Kind == FormulaCriteriaOperator.Equal) return !value.HasValue;
                if (criterion.Kind == FormulaCriteriaOperator.NotEqual) return value.HasValue;
            }
            return MatchesCriteria(value, criterion);
        }
    }
}
