using OfficeIMO.Excel.LegacyXls.Biff;

namespace OfficeIMO.Excel.LegacyXls.Write {
    /// <summary>
    /// Finds the built-in function a formula text calls, for the native formula writers.
    /// </summary>
    internal static class LegacyXlsFormulaFunctionWriterMetadata {
        /// <summary>Reads the function name before the first parenthesis and finds its built-in identifier.</summary>
        internal static bool TryGetFunction(string formulaText, out ushort functionId, out bool isFixed, out int argumentStart) {
            functionId = 0;
            isFixed = false;
            argumentStart = 0;
            int openParenthesis = formulaText.IndexOf('(');
            if (openParenthesis <= 0) return false;

            argumentStart = openParenthesis + 1;
            string name = formulaText.Substring(0, openParenthesis).Trim();
            // IF and CHOOSE need jump tokens, and IFERROR is a function only in BIFF12. Their own encoders write them.
            return !name.Equals("IF", StringComparison.OrdinalIgnoreCase)
                && !name.Equals("CHOOSE", StringComparison.OrdinalIgnoreCase)
                && !name.Equals("IFERROR", StringComparison.OrdinalIgnoreCase)
                && BiffFormulaFunctionMetadata.TryGetFunction(name, out functionId, out isFixed);
        }

        internal static bool IsVolatileFixedFunction(ushort functionId) {
            return functionId == 0x003f
                || functionId == 0x004a
                || functionId == 0x00dd;
        }
    }
}
