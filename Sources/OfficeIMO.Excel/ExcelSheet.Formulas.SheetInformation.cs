namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private bool TryEvaluateSheetInformation(string function, string arguments, out FormulaArgumentValue result) {
            result = default;
            IReadOnlyList<string> tokens = SplitFormulaArguments(arguments, preserveEmpty: true);
            if (tokens.Count > 1) return false;
            bool countSheets = function == "SHEETS";
            var catalog = GetFormulaDefinedNameCatalog();
            if (tokens.Count == 0 || string.IsNullOrWhiteSpace(tokens[0])) {
                result = countSheets ? FormulaArgumentValue.FromNumber(catalog.Sheets.Count) : ResolveSheetNumber(catalog, Name);
                return true;
            }

            string token = tokens[0].Trim();
            if (TryGetFormulaSheetSpan(token, out FormulaSheetSpan span, out bool isSheetSpan)) {
                result = FormulaArgumentValue.FromNumber(countSheets ? span.Last - span.First + 1 : span.First + 1);
                return true;
            }
            if (isSheetSpan) {
                result = FormulaArgumentValue.Error("#REF!");
                return true;
            }

            if (TryResolveSheetInformationReference(token, out string referenceSheet, out bool crossSheetUnion)) {
                result = crossSheetUnion ? FormulaArgumentValue.Error("#VALUE!")
                    : countSheets ? FormulaArgumentValue.FromNumber(1) : ResolveSheetNumber(catalog, referenceSheet);
                return true;
            }

            if (TryResolveFormulaArgument(token, out FormulaArgumentValue value) && !value.IsUnresolvedFormula) {
                if (value.IsError) result = value;
                else if (!countSheets && !value.Number.HasValue && value.Text != null) result = ResolveSheetNumber(catalog, value.Text);
                else result = FormulaArgumentValue.Error("#N/A");
                return true;
            }
            if (ExcelReference.TryParse(token, out _)) {
                result = FormulaArgumentValue.Error("#REF!");
                return true;
            }
            if (TrySplitQualifiedReference(token, out _, out string name) && IsFormulaDefinedNameToken(name)) {
                result = FormulaArgumentValue.Error("#NAME?");
                return true;
            }
            return false;
        }

        private bool TryResolveSheetInformationReference(string token, out string sheetName, out bool crossSheetUnion) {
            sheetName = string.Empty;
            crossSheetUnion = false;
            if (TryResolveSheetInformationRange(token, out ExcelSheet referenceSheet)) {
                sheetName = referenceSheet.Name;
                return true;
            }
            if (token.Length < 3 || token[0] != '(' || !TryFindClosingFormulaParenthesis(token, 0, out int end)
                || end != token.Length - 1) return false;

            IReadOnlyList<string> areas = SplitFormulaArguments(token.Substring(1, end - 1), preserveEmpty: true);
            foreach (string area in areas) {
                if (!TryResolveSheetInformationRange(area.Trim(), out ExcelSheet areaSheet)) return false;
                if (sheetName.Length == 0) sheetName = areaSheet.Name;
                else if (!string.Equals(sheetName, areaSheet.Name, StringComparison.OrdinalIgnoreCase)) crossSheetUnion = true;
            }
            return sheetName.Length != 0;
        }

        private bool TryResolveSheetInformationRange(string token, out ExcelSheet sheet) =>
            TryResolveFormulaRangeReference(token, out sheet, out _, out _, out _, out _)
            || TryParseQualifiedFormulaWholeRange(token, null, out sheet, out _, out _, out _, out _, out _);

        private static FormulaArgumentValue ResolveSheetNumber(FormulaDefinedNameResolutionCatalog catalog, string name) {
            if (catalog.TryGetSheet(name, out int index, out _)) return FormulaArgumentValue.FromNumber(index + 1);
            // Worksheet reference lookup omits charts and other tab types. SHEET names can name any tab.
            for (index = 0; index < catalog.Sheets.Count; index++) {
                if (string.Equals(catalog.Sheets[index].Name, name, StringComparison.OrdinalIgnoreCase)) {
                    return FormulaArgumentValue.FromNumber(index + 1);
                }
            }
            return FormulaArgumentValue.Error("#N/A");
        }
    }
}
