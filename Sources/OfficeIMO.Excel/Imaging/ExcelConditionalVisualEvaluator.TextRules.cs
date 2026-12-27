namespace OfficeIMO.Excel {
    internal static partial class ExcelConditionalVisualEvaluator {
        private static bool IsTextRule(ExcelConditionalFormat rule) =>
            rule.Type == ExcelConditionalFormatType.ContainsText ||
            rule.Type == ExcelConditionalFormatType.NotContainsText ||
            rule.Type == ExcelConditionalFormatType.BeginsWith ||
            rule.Type == ExcelConditionalFormatType.EndsWith;

        private static bool CanEvaluateTextRule(ExcelConditionalFormat rule) =>
            !string.IsNullOrEmpty(rule.Text);

        private static void ApplyTextRuleFormat(
            IReadOnlyList<ExcelVisualCell> cells,
            ExcelConditionalFormat rule,
            Dictionary<string, ExcelConditionalCellFormat> formats,
            HashSet<string> stoppedCells) {
            if (!CanEvaluateTextRule(rule)) {
                return;
            }

            foreach (ExcelVisualCell cell in GetRuleCells(cells, rule.Range)) {
                string key = Key(cell.Row, cell.Column);
                if (stoppedCells.Contains(key) || !TextRuleMatches(cell.RuleText, rule)) {
                    continue;
                }

                ApplyDifferentialFormat(rule, key, formats);

                if (rule.StopIfTrue) {
                    stoppedCells.Add(key);
                }
            }
        }

        /// <summary>Reads the text that a cell value rule tests for equality, such as <c>"open"</c>.</summary>
        private static bool TryReadTextOperand(ExcelConditionalFormat rule, out string? text) {
            text = null;
            if (rule.Operator is not (ExcelConditionalFormattingOperator.Equal or ExcelConditionalFormattingOperator.NotEqual)) return false;
            string formula = rule.Formulas[0].Trim();
            if (formula.Length < 2 || formula[0] != '"' || formula[formula.Length - 1] != '"') return false;
            string content = formula.Substring(1, formula.Length - 2);
            if (content.Replace("\"\"", string.Empty).IndexOf('"') >= 0) return false;
            text = content.Replace("\"\"", "\"");
            return true;
        }

        // Excel compares text without regard to case, and a blank cell equals empty text. A number never equals text, whatever it shows.
        private static bool MatchesTextOperand(ExcelVisualCell cell, ExcelConditionalFormat rule, string text) =>
            cell.ValueKind != ExcelVisualCellValueKind.Error &&
            (cell.ValueKind is ExcelVisualCellValueKind.Text or ExcelVisualCellValueKind.Blank &&
                string.Equals(cell.RuleText ?? string.Empty, text, StringComparison.OrdinalIgnoreCase)) == (rule.Operator == ExcelConditionalFormattingOperator.Equal);

        private static bool TextRuleMatches(string? value, ExcelConditionalFormat rule) {
            string cellText = value ?? string.Empty;
            string text = rule.Text ?? string.Empty;
            if (rule.Type == ExcelConditionalFormatType.ContainsText) {
                return cellText.IndexOf(text, StringComparison.OrdinalIgnoreCase) >= 0;
            }

            if (rule.Type == ExcelConditionalFormatType.NotContainsText) {
                return cellText.IndexOf(text, StringComparison.OrdinalIgnoreCase) < 0;
            }

            if (rule.Type == ExcelConditionalFormatType.BeginsWith) {
                return cellText.StartsWith(text, StringComparison.OrdinalIgnoreCase);
            }

            return rule.Type == ExcelConditionalFormatType.EndsWith &&
                cellText.EndsWith(text, StringComparison.OrdinalIgnoreCase);
        }
    }
}
