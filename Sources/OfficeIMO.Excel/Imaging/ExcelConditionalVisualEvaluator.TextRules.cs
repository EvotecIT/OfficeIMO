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
