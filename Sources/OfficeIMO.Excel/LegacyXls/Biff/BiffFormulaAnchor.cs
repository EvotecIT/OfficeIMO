namespace OfficeIMO.Excel.LegacyXls.Biff {
    internal static class BiffFormulaAnchor {
        internal static bool TryGetRuleAnchor(IReadOnlyList<string> ranges, out int zeroBasedRow, out int zeroBasedColumn) {
            zeroBasedRow = 0;
            zeroBasedColumn = 0;
            if (!ExcelSheet.TryGetRuleOrigin(string.Join(" ", ranges), out var origin)) {
                return false;
            }

            zeroBasedRow = origin.Row - 1;
            zeroBasedColumn = origin.Column - 1;
            return true;
        }
    }
}
