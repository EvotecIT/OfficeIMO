using System.Text;

namespace OfficeIMO.Excel.Xlsb.Biff12;

/// <summary>
/// Future functions (MS-XLSB 2.5.98.10 Ftab, Future Function table) that a formula calls through
/// PtgFuncVar 0x00FF with a PtgName to a BrtName whose fFutureFunction bit is set.
/// </summary>
internal static class XlsbFutureFunctions {
    /// <summary>The fixed BrtName flags of a future-function name: fHidden, fFunc, fProc and fFutureFunction.</summary>
    internal const uint NameFlags = 0x0002000BU;

    /// <summary>fCalcExp, which Excel also sets on the names of the functions that get something from the web or a file.</summary>
    private const uint ExternalDataFlag = 0x00000010U;

    /// <summary>fFutureFunction in the BrtName flags.</summary>
    internal const uint FutureFunctionFlag = 0x00020000U;

    /// <summary>The text SpreadsheetML stores for a future-function defined name.</summary>
    internal const string NameFormulaText = "#NAME?";

    /// <summary>
    /// The BrtName flags of a function handed over by name and of a function that the workbook doesn't define: hidden macro names with a #NAME? formula, like a future function but without its flag.
    /// </summary>
    internal const uint DeclaredNameFlags = 0x0000000BU;

    /// <summary>The flags Excel sets on the name of a LET variable or a LAMBDA parameter: fHidden, fProc, fCalcExp and fFutureFunction.</summary>
    internal const uint ParameterFlags = 0x00020019U;

    /// <summary>
    /// The function Excel joins text constants with that are longer than the 255 characters of a PtgStr, such as the list of
    /// a data validation. The published table names it _xlfn.LONGTEXT.
    /// </summary>
    internal const string LongText = "_xlfn._LONGTEXT";

    /// <summary>The most characters of a PtgStr (MS-XLSB 2.5.98.74).</summary>
    internal const int MaximumTextLength = 255;

    /// <summary>Reads a formula that is one text constant and nothing else.</summary>
    internal static bool TryReadTextConstant(string formula, out string text) {
        text = formula.Trim();
        if (text.StartsWith("=", StringComparison.Ordinal)) text = text.Substring(1).TrimStart();
        if (text.Length < 2 || text[0] != '"' || text[text.Length - 1] != '"') return false;
        text = text.Substring(1, text.Length - 2);
        string unquoted = text.Replace("\"\"", string.Empty);
        text = text.Replace("\"\"", "\"");
        return unquoted.IndexOf('"') < 0;
    }

    /// <summary>The call that stands for a text constant of more than 255 characters.</summary>
    internal static string JoinLongText(string text) {
        var parts = new List<string>();
        for (int start = 0, length; start < text.Length; start += length) {
            length = Math.Min(MaximumTextLength, text.Length - start);
            // Each part is decoded alone, so a surrogate pair stays in one.
            if (start + length < text.Length && char.IsHighSurrogate(text[start + length - 1])) length--;
            parts.Add("\"" + text.Substring(start, length).Replace("\"", "\"\"") + "\"");
        }
        return LongText + "(" + string.Join(",", parts) + ")";
    }

    /// <summary>
    /// Gives the text constant that a call of the long text function stands for, and any other formula unchanged. Excel
    /// stores such calls in .xlsx files too.
    /// </summary>
    internal static string ExpandLongText(string formula) {
        string call = formula.Trim();
        if (call.StartsWith("=", StringComparison.Ordinal)) call = call.Substring(1).TrimStart();
        int start = call.IndexOf('(') + 1;
        if (start == 0 || call[call.Length - 1] != ')'
            || call.Substring(0, start - 1).TrimEnd().ToUpperInvariant() is not ("_XLFN._LONGTEXT" or "_XLFN.LONGTEXT")) return formula;
        var text = new StringBuilder("\"");
        for (int index = start; ; index++) {
            while (index < call.Length && char.IsWhiteSpace(call[index])) index++;
            if (index >= call.Length || call[index] != '"') return formula;
            int end = ++index;
            while (end < call.Length && (call[end] != '"' || end + 1 < call.Length && call[end + 1] == '"')) end += call[end] == '"' ? 2 : 1;
            if (end >= call.Length) return formula;
            text.Append(call, index, end - index);
            for (index = end + 1; index < call.Length && char.IsWhiteSpace(call[index]);) index++;
            if (index == call.Length - 1) return text.Append('"').ToString();
            if (index >= call.Length || call[index] != ',') return formula;
        }
    }

    /// <summary>Whether a formula is one text constant that is too long for an ordinary data validation of SpreadsheetML.</summary>
    internal static bool IsLongTextConstant(string? formula) =>
        formula != null && TryReadTextConstant(formula, out string text) && text.Length > MaximumTextLength;

    internal const string ParameterPrefix = "_xlpm.", OptionalParameterPrefix = "_xlop.", FunctionArgumentPrefix = "_xleta.";

    // These take the names of LET and LAMBDA, which only .xlsb writing supports.
    private static readonly HashSet<string> LambdaFunctions = new(StringComparer.OrdinalIgnoreCase) {
        "_xlfn.LAMBDA", "_xlfn.LET", "_xlfn.MAKEARRAY", "_xlfn.MAP", "_xlfn.REDUCE", "_xlfn.SCAN", "_xlfn.BYCOL", "_xlfn.BYROW",
        "_xlfn.ISOMITTED", "_xlfn.GROUPBY", "_xlfn.PIVOTBY"
    };

    private static readonly Dictionary<string, string> Names = new[] {
        "_xlfn.ACOT", "_xlfn.ACOTH", "_xlfn.AGGREGATE", "_xlfn.ARABIC", "_xlfn.BASE", "_xlfn.BETA.DIST", "_xlfn.BETA.INV",
        "_xlfn.BINOM.DIST", "_xlfn.BINOM.DIST.RANGE", "_xlfn.BINOM.INV", "_xlfn.BITAND", "_xlfn.BITLSHIFT", "_xlfn.BITOR",
        "_xlfn.BITRSHIFT", "_xlfn.BITXOR", "_xlfn.BYCOL", "_xlfn.BYROW", "_xlfn.CEILING.MATH", "_xlfn.CEILING.PRECISE",
        "_xlfn.CHISQ.DIST", "_xlfn.CHISQ.DIST.RT", "_xlfn.CHISQ.INV", "_xlfn.CHISQ.INV.RT", "_xlfn.CHISQ.TEST",
        "_xlfn.CHOOSECOLS", "_xlfn.CHOOSEROWS", "_xlfn.COMBINA", "_xlfn.CONCAT", "_xlfn.CONFIDENCE.NORM",
        "_xlfn.CONFIDENCE.T", "_xlfn.COPILOT", "_xlfn.COT", "_xlfn.COTH", "_xlfn.COVARIANCE.P", "_xlfn.COVARIANCE.S",
        "_xlfn.CSC", "_xlfn.CSCH", "_xlfn.DAYS", "_xlfn.DECIMAL", "_xlfn.DROP", "_xlfn.ECMA.CEILING", "_xlfn.ERF.PRECISE",
        "_xlfn.ERFC.PRECISE", "_xlfn.EXPAND", "_xlfn.EXPON.DIST", "_xlfn.F.DIST", "_xlfn.F.DIST.RT", "_xlfn.F.INV",
        "_xlfn.F.INV.RT", "_xlfn.FIELDVALUE", "_xlfn.FILTERXML", "_xlfn.FLOOR.MATH", "_xlfn.FLOOR.PRECISE",
        "_xlfn.FORECAST.ETS", "_xlfn.FORECAST.ETS.CONFINT", "_xlfn.FORECAST.ETS.SEASONALITY", "_xlfn.FORECAST.ETS.STAT",
        "_xlfn.FORECAST.LINEAR", "_xlfn.FORMULATEXT", "_xlfn.GAMMA", "_xlfn.GAMMA.DIST", "_xlfn.GAMMA.INV",
        "_xlfn.GAMMALN.PRECISE", "_xlfn.GAUSS", "_xlfn.HSTACK", "_xlfn.HYPGEOM.DIST", "_xlfn.IFNA", "_xlfn.IFS",
        "_xlfn.IMCOSH", "_xlfn.IMCOT", "_xlfn.IMCSC", "_xlfn.IMCSCH", "_xlfn.IMSEC", "_xlfn.IMSECH", "_xlfn.IMSINH",
        "_xlfn.IMTAN", "_xlfn.ISFORMULA", "_xlfn.ISO.CEILING", "_xlfn.ISOMITTED", "_xlfn.ISOWEEKNUM", "_xlfn.LAMBDA",
        "_xlfn.LET", "_xlfn.LOGNORM.DIST", "_xlfn.LOGNORM.INV", "_xlfn.LONGTEXT", "_xlfn.MAKEARRAY", "_xlfn.MAP",
        "_xlfn.MAXIFS", "_xlfn.MINIFS", "_xlfn.MODE.MULT", "_xlfn.MODE.SNGL", "_xlfn.MUNIT", "_xlfn.NEGBINOM.DIST",
        "_xlfn.NETWORKDAYS.INTL", "_xlfn.NORM.DIST", "_xlfn.NORM.INV", "_xlfn.NORM.S.DIST", "_xlfn.NORM.S.INV",
        "_xlfn.NUMBERVALUE", "_xlfn.PDURATION", "_xlfn.PERCENTILE.EXC", "_xlfn.PERCENTILE.INC", "_xlfn.PERCENTRANK.EXC",
        "_xlfn.PERCENTRANK.INC", "_xlfn.PERMUTATIONA", "_xlfn.PHI", "_xlfn.POISSON.DIST", "_xlfn.PQSOURCE",
        "_xlfn.PYTHON_STR", "_xlfn.PYTHON_TYPE", "_xlfn.PYTHON_TYPENAME", "_xlfn.QUARTILE.EXC", "_xlfn.QUARTILE.INC",
        "_xlfn.QUERYSTRING", "_xlfn.RANDARRAY", "_xlfn.RANK.AVG", "_xlfn.RANK.EQ", "_xlfn.RRI", "_xlfn.SEC", "_xlfn.SECH",
        "_xlfn.SEQUENCE", "_xlfn.SHEET", "_xlfn.SHEETS", "_xlfn.SKEW.P", "_xlfn.SORTBY", "_xlfn.STDEV.P", "_xlfn.STDEV.S",
        "_xlfn.SWITCH", "_xlfn.T.DIST", "_xlfn.T.DIST.2T", "_xlfn.T.DIST.RT", "_xlfn.T.INV", "_xlfn.T.INV.2T",
        "_xlfn.T.TEST", "_xlfn.TAKE", "_xlfn.TEXTAFTER", "_xlfn.TEXTBEFORE", "_xlfn.TEXTJOIN", "_xlfn.TEXTSPLIT",
        "_xlfn.TOCOL", "_xlfn.TOROW", "_xlfn.UNICHAR", "_xlfn.UNICODE", "_xlfn.UNIQUE", "_xlfn.VAR.P", "_xlfn.VAR.S",
        "_xlfn.VSTACK", "_xlfn.WEBSERVICE", "_xlfn.WEIBULL.DIST", "_xlfn.WORKDAY.INTL", "_xlfn.WRAPCOLS",
        "_xlfn.WRAPROWS", "_xlfn.XLOOKUP", "_xlfn.XOR", "_xlfn.Z.TEST", "_xlfn._xlws.FILTER", "_xlfn._xlws.PY",
        "_xlfn._xlws.SORT",
        // The published table leaves these out, although Excel stores them in the same way.
        LongText, "_xlfn.ANCHORARRAY", "_xlfn.ARRAYTOTEXT", "_xlfn.DETECTLANGUAGE", "_xlfn.ENCODEURL", "_xlfn.F.TEST", "_xlfn.GROUPBY",
        "_xlfn.IMAGE", "_xlfn.IMPORTCSV", "_xlfn.IMPORTTEXT", "_xlfn.PERCENTOF", "_xlfn.PIVOTBY", "_xlfn.REDUCE", "_xlfn.REGEXEXTRACT",
        "_xlfn.REGEXREPLACE", "_xlfn.REGEXTEST", "_xlfn.SCAN", "_xlfn.SINGLE", "_xlfn.STOCKHISTORY", "_xlfn.TRANSLATE", "_xlfn.TRIMRANGE",
        "_xlfn.VALUETOTEXT", "_xlfn.XMATCH",
        // A1.:.B9, A1:.B9 and A1.:B9, ranges without the empty rows and columns around them.
        "_xlfn._TRO_ALL", "_xlfn._TRO_TRAILING", "_xlfn._TRO_LEADING"
    }.ToDictionary(name => name, name => name, StringComparer.OrdinalIgnoreCase);

    /// <summary>Returns the table spelling of a future-function name, or false when the name is not one.</summary>
    internal static bool TryGetName(string name, out string canonical) {
        if (Names.TryGetValue(name, out string? found)) {
            canonical = found;
            return true;
        }
        canonical = string.Empty;
        return false;
    }

    /// <summary>True for a future function whose call a native XLSB formula can encode. PY takes Python-specific parameters.</summary>
    internal static bool IsEncodable(string canonical) => Names.ContainsKey(canonical) && !canonical.Equals("_xlfn._xlws.PY", StringComparison.OrdinalIgnoreCase);

    /// <summary>The BrtName flags for a name that a formula needs although the workbook doesn't define it.</summary>
    internal static uint FlagsOf(string name) => IsParameterName(name) ? ParameterFlags : IsDeclaredName(name) ? DeclaredNameFlags
        : name.ToUpperInvariant() is "_XLFN.DETECTLANGUAGE" or "_XLFN.IMAGE" or "_XLFN.IMPORTCSV" or "_XLFN.IMPORTTEXT" or "_XLFN.STOCKHISTORY" or "_XLFN.TRANSLATE"
            ? NameFlags | ExternalDataFlag : NameFlags;

    /// <summary>
    /// The class Excel stores a call with where a reference can stand: a reference for functions that can give one and for lambdas,
    /// an array for functions that give several values, and otherwise a value.
    /// </summary>
    internal static byte CallResult(string name) {
        if (name is "_xlfn.TRIMRANGE" or "_xlfn._TRO_ALL" or "_xlfn._TRO_TRAILING" or "_xlfn._TRO_LEADING" or "_xlfn.XLOOKUP" or "_xlfn.ANCHORARRAY" or "_xlfn.LET"
            or "_xlfn.IFS" or "_xlfn.SWITCH"
            || !IsEncodable(name)) return ExcelNativeFormulaOperandTypes.Reference;
        return ExcelFormulaSpills.ReturnsArray(name.Substring(name.LastIndexOf(name.StartsWith("_xlfn._xlws.", StringComparison.Ordinal) ? "_xlws." : "_xlfn.", StringComparison.Ordinal) + 6))
            ? ExcelNativeFormulaOperandTypes.Array : ExcelNativeFormulaOperandTypes.Value;
    }

    internal static bool TakesLambdaNames(string canonical) => LambdaFunctions.Contains(canonical);

    /// <summary>True for the stored name of a LET variable, a LAMBDA parameter or a function handed over by name.</summary>
    internal static bool IsLambdaName(string name) {
        if (name.Length > 255) return false;
        if (name.StartsWith(FunctionArgumentPrefix, StringComparison.OrdinalIgnoreCase)) return name.Length > FunctionArgumentPrefix.Length;
        if (!name.StartsWith(ParameterPrefix, StringComparison.OrdinalIgnoreCase) && !name.StartsWith(OptionalParameterPrefix, StringComparison.OrdinalIgnoreCase)) return false;
        // parameter_name (2.5.98.10): a name that is neither a cell nor a logical value.
        string parameter = name.Substring(ParameterPrefix.Length);
        return parameter.Length != 0 && (char.IsLetter(parameter[0]) || parameter[0] is '_' or '\\')
            && !parameter.Equals("TRUE", StringComparison.OrdinalIgnoreCase) && !parameter.Equals("FALSE", StringComparison.OrdinalIgnoreCase)
            && !(ExcelA1.TryParseCellReferenceFast(parameter, out int row, out int column) && row <= ExcelA1.MaxRows && column <= ExcelA1.MaxColumns);
    }

    /// <summary>
    /// True for the name of a function that a formula can call although the workbook doesn't define it, such as one of an
    /// add-in (user-defined-params, 2.5.98.10). Names with a prefix of newer Excel functions stand for something else.
    /// </summary>
    internal static bool IsUndefinedFunctionName(string name) =>
        name.Length is > 0 and <= 255 && (char.IsLetter(name[0]) || name[0] is '_' or '\\') && name.All(ExcelFormulaSyntaxTree.IsNamePart)
            && !name.StartsWith("_xlfn.", StringComparison.OrdinalIgnoreCase) && !name.StartsWith("_xlnm.", StringComparison.OrdinalIgnoreCase)
            && !name.StartsWith(ParameterPrefix, StringComparison.OrdinalIgnoreCase) && !name.StartsWith(OptionalParameterPrefix, StringComparison.OrdinalIgnoreCase)
            && !name.StartsWith(FunctionArgumentPrefix, StringComparison.OrdinalIgnoreCase)
            && !name.Equals("TRUE", StringComparison.OrdinalIgnoreCase) && !name.Equals("FALSE", StringComparison.OrdinalIgnoreCase)
            && !(ExcelA1.TryParseCellReferenceFast(name, out int row, out int column) && row <= ExcelA1.MaxRows && column <= ExcelA1.MaxColumns);

    /// <summary>True for a name that a formula declares by using it, and that the workbook lists only for the formula's tokens.</summary>
    internal static bool IsDeclaredName(string name) => IsLambdaName(name) || IsUndefinedFunctionName(name);

    /// <summary>True for the BrtName of a name that a formula refers to although the workbook doesn't define it: one without a formula.</summary>
    internal static bool IsUndefinedNameRecord(Model.XlsbDefinedName name) =>
        name.Flags == 0U && name.LocalSheetIndex == uint.MaxValue && name.FormulaTokens.Length == 0;

    /// <summary>
    /// True for a BrtName that only stands for a name of LET or LAMBDA formulas, or for a function or a name that the workbook
    /// doesn't define.
    /// </summary>
    internal static bool IsDeclaredNameRecord(Model.XlsbDefinedName name) => IsUndefinedNameRecord(name) || IsParameterRecord(name) ||
        (name.Flags & (DeclaredNameFlags | 0x00000004U | FutureFunctionFlag)) == DeclaredNameFlags && name.LocalSheetIndex == uint.MaxValue && IsNameError(name.FormulaTokens) && IsDeclaredName(name.Name);

    /// <summary>True for a BrtName that is a future-function name with its fixed #NAME? formula.</summary>
    internal static bool IsFutureFunctionName(Model.XlsbDefinedName name) =>
        (name.Flags & FutureFunctionFlag) != 0 && IsNameError(name.FormulaTokens) && !IsParameterRecord(name);

    // Excel gives parameters the flag of future functions too.
    private static bool IsParameterRecord(Model.XlsbDefinedName name) =>
        (name.Flags & ParameterFlags) == ParameterFlags && name.LocalSheetIndex == uint.MaxValue && IsNameError(name.FormulaTokens) && IsParameterName(name.Name);

    internal static bool IsParameterName(string name) => IsLambdaName(name) && !name.StartsWith(FunctionArgumentPrefix, StringComparison.OrdinalIgnoreCase);

    private static bool IsNameError(byte[] formulaTokens) => formulaTokens.Length == 2 && formulaTokens[0] == 0x1C && formulaTokens[1] == 0x1D;
}
