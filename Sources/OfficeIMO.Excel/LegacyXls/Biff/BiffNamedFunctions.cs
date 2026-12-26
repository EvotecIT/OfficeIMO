using OfficeIMO.Excel.LegacyXls.Model;
using OfficeIMO.Excel.Xlsb.Biff12;

namespace OfficeIMO.Excel.LegacyXls.Biff {
    /// <summary>
    /// Functions BIFF8 has no function number for. A formula calls them by name through function 0x00FF: functions newer than
    /// Excel 2003 through a hidden defined name with the _xlfn. prefix, and Analysis ToolPak functions through an external name
    /// of the add-in supporting book.
    /// </summary>
    internal static class BiffNamedFunctions {
        private const string FutureFunctionPrefix = "_xlfn.";

        /// <summary>The most arguments such a call takes; the function name uses one of the 30 parameters.</summary>
        internal const int MaximumArguments = 29;

        // SpreadsheetML spells these without the prefix that their BIFF8 name has.
        private static readonly HashSet<string> UnprefixedFutureFunctions = new(StringComparer.OrdinalIgnoreCase) {
            "AVERAGEIF", "AVERAGEIFS", "COUNTIFS", "CUBEKPIMEMBER", "CUBEMEMBER", "CUBEMEMBERPROPERTY", "CUBERANKEDMEMBER",
            "CUBESET", "CUBESETCOUNT", "CUBEVALUE", "IFERROR", "ISO.CEILING", "NETWORKDAYS.INTL", "SUMIFS", "WORKDAY.INTL"
        };

        private static readonly HashSet<string> AddInFunctions = new(StringComparer.OrdinalIgnoreCase) {
            "ACCRINT", "ACCRINTM", "AMORDEGRC", "AMORLINC", "BESSELI", "BESSELJ", "BESSELK", "BESSELY", "BIN2DEC", "BIN2HEX",
            "BIN2OCT", "COMPLEX", "CONVERT", "COUPDAYBS", "COUPDAYS", "COUPDAYSNC", "COUPNCD", "COUPNUM", "COUPPCD", "CUMIPMT",
            "CUMPRINC", "DEC2BIN", "DEC2HEX", "DEC2OCT", "DELTA", "DISC", "DOLLARDE", "DOLLARFR", "DURATION", "EDATE", "EFFECT",
            "EOMONTH", "ERF", "ERFC", "FACTDOUBLE", "FVSCHEDULE", "GCD", "GESTEP", "HEX2BIN", "HEX2DEC", "HEX2OCT", "IMABS",
            "IMAGINARY", "IMARGUMENT", "IMCONJUGATE", "IMCOS", "IMDIV", "IMEXP", "IMLN", "IMLOG10", "IMLOG2", "IMPOWER",
            "IMPRODUCT", "IMREAL", "IMSIN", "IMSQRT", "IMSUB", "IMSUM", "INTRATE", "ISEVEN", "ISODD", "LCM", "MDURATION", "MROUND",
            "MULTINOMIAL", "NETWORKDAYS", "NOMINAL", "OCT2BIN", "OCT2DEC", "OCT2HEX", "ODDFPRICE", "ODDFYIELD", "ODDLPRICE",
            "ODDLYIELD", "PRICE", "PRICEDISC", "PRICEMAT", "QUOTIENT", "RANDBETWEEN", "RECEIVED", "SERIESSUM", "SQRTPI", "TBILLEQ",
            "TBILLPRICE", "TBILLYIELD", "WEEKNUM", "WORKDAY", "XIRR", "XNPV", "YEARFRAC", "YIELD", "YIELDDISC", "YIELDMAT"
        };

        /// <summary>Gets the defined name BIFF8 stores for a function newer than Excel 2003.</summary>
        internal static bool TryGetFutureFunctionName(string function, out string storedName) {
            if (UnprefixedFutureFunctions.Contains(function)) {
                storedName = FutureFunctionPrefix + function.ToUpperInvariant();
                return true;
            }
            // Some applications write the prefix here as well.
            if (function.StartsWith(FutureFunctionPrefix, StringComparison.OrdinalIgnoreCase)
                && UnprefixedFutureFunctions.Contains(function.Substring(FutureFunctionPrefix.Length))) {
                storedName = FutureFunctionPrefix + function.Substring(FutureFunctionPrefix.Length).ToUpperInvariant();
                return true;
            }
            return XlsbFutureFunctions.TryGetName(function, out storedName) && XlsbFutureFunctions.IsEncodable(storedName)
                && !XlsbFutureFunctions.TakesLambdaNames(storedName);
        }

        /// <summary>Whether a defined name only stands for a function newer than Excel 2003.</summary>
        internal static bool IsFutureFunctionName(LegacyXlsDefinedName name) =>
            name.IsFunction && name.Hidden && !name.LocalSheetIndex.HasValue && name.Reference == "#NAME?"
            && name.Name.StartsWith(FutureFunctionPrefix, StringComparison.OrdinalIgnoreCase);

        internal static bool IsAddInFunction(string function) => AddInFunctions.Contains(function);

        /// <summary>Gets the SpreadsheetML spelling of a function that a BIFF8 formula calls by name.</summary>
        internal static string ToSpreadsheetName(string storedName) =>
            storedName.StartsWith(FutureFunctionPrefix, StringComparison.OrdinalIgnoreCase)
            && UnprefixedFutureFunctions.Contains(storedName.Substring(FutureFunctionPrefix.Length))
                ? storedName.Substring(FutureFunctionPrefix.Length)
                : storedName;

        /// <summary>Lists the names in front of an opening parenthesis, outside text and quoted sheet names.</summary>
        internal static IEnumerable<string> EnumerateCalls(string formula) {
            char quote = '\0';
            for (int index = 0; index < formula.Length; index++) {
                char current = formula[index];
                if (quote != '\0') {
                    // A doubled quote closes and reopens the text.
                    if (current == quote) quote = '\0';
                    continue;
                }
                if (current is '"' or '\'') {
                    quote = current;
                    continue;
                }
                if (current != '(') continue;

                int end = index;
                while (end > 0 && char.IsWhiteSpace(formula[end - 1])) end--;
                int start = end;
                while (start > 0 && (char.IsLetterOrDigit(formula[start - 1]) || formula[start - 1] is '_' or '.')) start--;
                if (start < end) yield return formula.Substring(start, end - start);
            }
        }
    }
}
