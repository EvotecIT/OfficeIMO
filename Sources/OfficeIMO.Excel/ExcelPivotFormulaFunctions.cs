namespace OfficeIMO.Excel {
    /// <summary>
    /// The functions that Excel refuses in the formulas of calculated fields and items. A workbook that has one of them there
    /// doesn't open in Excel, whatever its format.
    /// </summary>
    internal static class ExcelPivotFormulaFunctions {
        private static readonly HashSet<string> Refused = new(StringComparer.OrdinalIgnoreCase) {
            // The result can change without a change of the source, or it depends on a place in the workbook.
            "NOW", "TODAY", "RAND", "RANDARRAY", "RANDBETWEEN", "INDIRECT", "OFFSET", "CELL", "INFO", "INDEX", "GETPIVOTDATA",
            // Database functions.
            "DAVERAGE", "DCOUNT", "DCOUNTA", "DGET", "DMAX", "DMIN", "DPRODUCT", "DSTDEV", "DSTDEVP", "DSUM", "DVAR", "DVARP",
            // These need a range of cells, which a pivot formula can't have.
            "SUMIF", "SUMIFS", "COUNTIF", "COUNTIFS", "COUNTBLANK", "AVERAGEIF", "AVERAGEIFS", "MINIFS", "MAXIFS", "SUBTOTAL", "AGGREGATE"
        };

        internal static bool IsRefused(string function) =>
            Refused.Contains(function.StartsWith("_xlfn.", StringComparison.OrdinalIgnoreCase) ? function.Substring(6) : function);

        /// <summary>The first refused function that a formula calls, or null. Texts, quoted names and items in brackets are not calls.</summary>
        internal static string? FindRefused(string formula) {
            for (int position = 0; position < formula.Length;) {
                char character = formula[position];
                if (character is '"' or '\'' or '[') {
                    int end = formula.IndexOf(character == '[' ? ']' : character, position + 1);
                    if (end < 0) return null;
                    position = end + 1; // A doubled quote starts the next part of the same text.
                    continue;
                }
                int start = position;
                while (position < formula.Length && (char.IsLetterOrDigit(formula[position]) || formula[position] is '_' or '.')) position++;
                if (position == start) {
                    position++;
                    continue;
                }
                int next = position;
                while (next < formula.Length && char.IsWhiteSpace(formula[next])) next++;
                string name = formula.Substring(start, position - start);
                if (next < formula.Length && formula[next] == '(' && IsRefused(name)) return name.ToUpperInvariant();
            }
            return null;
        }
    }
}
