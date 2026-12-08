using System.Text;

namespace OfficeIMO.Excel;

/// <summary>Prepares qualified formula functions for their XLSX storage spelling.</summary>
internal static class ExcelFormulaStorage {
    private static readonly string[] QualifiedFutureFunctions = {
        "TEXTJOIN", "IFNA", "MINIFS", "MAXIFS",
        "IFS", "CONCAT", "TEXTBEFORE", "TEXTAFTER", "REGEXEXTRACT", "NUMBERVALUE", "UNICHAR",
        "UNICODE", "RANDARRAY", "XLOOKUP", "XMATCH", "SWITCH", "STDEV.S", "STDEV.P",
        "VAR.S", "VAR.P", "XOR", "REGEXTEST", "REGEXREPLACE",
        "CEILING.MATH", "FLOOR.MATH", "COVARIANCE.P", "COVARIANCE.S",
        "RANK.EQ", "RANK.AVG", "MODE.SNGL", "MODE.MULT", "PERCENTILE.INC", "PERCENTILE.EXC",
        "PERCENTRANK.INC", "PERCENTRANK.EXC", "QUARTILE.INC", "QUARTILE.EXC",
        "FORECAST.LINEAR", "FORMULATEXT", "ISFORMULA", "ISOWEEKNUM", "DAYS", "TAKE", "DROP",
        "CHOOSECOLS", "CHOOSEROWS", "RRI", "PDURATION", "LET", "LAMBDA", "MAP",
        "REDUCE", "SCAN", "BYROW", "BYCOL", "MAKEARRAY", "TOCOL", "TOROW",
        "WRAPROWS", "WRAPCOLS", "EXPAND", "PHI", "GAUSS", "ISOMITTED", "TRIMRANGE",
        "BINOM.DIST", "POISSON.DIST", "EXPON.DIST", "LOGNORM.DIST", "LOGNORM.INV", "SHEET", "SHEETS",
        "BETA.DIST", "BETA.INV", "GAMMA.DIST", "GAMMA.INV", "BITAND", "BITOR", "BITXOR",
        "BITLSHIFT", "BITRSHIFT", "WEIBULL.DIST", "ACOT", "ACOTH", "COT", "COTH",
        "CSC", "CSCH", "SEC", "SECH", "CONFIDENCE.NORM", "CONFIDENCE.T", "F.DIST",
        "F.DIST.RT", "F.INV", "F.INV.RT", "AGGREGATE", "CEILING.PRECISE", "FLOOR.PRECISE", "GAMMA",
        "GAMMALN.PRECISE", "ERF.PRECISE", "ERFC.PRECISE", "IMCOSH", "IMCOT", "IMCSC", "IMCSCH", "IMSEC", "IMSECH",
        "IMSINH", "IMTAN", "ARABIC", "BASE", "DECIMAL", "COMBINA", "MUNIT", "PERMUTATIONA", "BINOM.DIST.RANGE",
        "BINOM.INV", "CHISQ.TEST", "F.TEST", "T.TEST", "Z.TEST", "HYPGEOM.DIST", "NEGBINOM.DIST", "SKEW.P",
        "ARRAYTOTEXT", "VALUETOTEXT", "PERCENTOF", "GROUPBY", "PIVOTBY", "FORECAST.ETS", "FORECAST.ETS.CONFINT",
        "FORECAST.ETS.SEASONALITY", "FORECAST.ETS.STAT", "VSTACK", "HSTACK", "TEXTSPLIT", "SORTBY"
    };
    private static readonly string[] QualifiedArrayFunctions = { "SEQUENCE", "UNIQUE", "SORT", "FILTER" };

    /// <summary>Prefixes qualified future-function calls while preserving literals, references, and authored prefixes.</summary>
    internal static string PrepareForXlsx(string formula, bool qualifyArrayFunctions = false) {
        bool containsSpillMarker = formula.IndexOf('#') >= 0;
        if (!containsSpillMarker && !MayContainFunction(formula, QualifiedFutureFunctions)
            && (!qualifyArrayFunctions || !MayContainFunction(formula, QualifiedArrayFunctions))) return formula;
        ExcelFormulaSyntaxTree syntax = ExcelFormulaSyntaxTree.Parse(formula);
        IReadOnlyList<ExcelSheet.FormulaLexicalBinding> bindings = ExcelSheet.GetFormulaLexicalBindings(formula);
        // GROUPBY and PIVOTBY take bare aggregation names, which Excel stores as eta-reduced lambdas.
        bool groupsValues = formula.IndexOf("GROUPBY", StringComparison.OrdinalIgnoreCase) >= 0
            || formula.IndexOf("PIVOTBY", StringComparison.OrdinalIgnoreCase) >= 0;
        var result = new StringBuilder(formula.Length + 6);
        bool changed = false;
        int offset = 0;
        foreach (ExcelFormulaSyntaxNode node in syntax.Nodes) {
            if (containsSpillMarker && node is ExcelFormulaReferenceSyntax reference
                && reference.Reference.Kind == ExcelReferenceKind.Cell && node.Text.EndsWith("#", StringComparison.Ordinal)) {
                result.Append("_xlfn.ANCHORARRAY(").Append(node.Text, 0, node.Text.Length - 1).Append(')');
                changed = true;
            } else if (bindings.Count != 0 && (node is ExcelFormulaNameSyntax || node is ExcelFormulaFunctionSyntax)
                && (offset == 0 || formula[offset - 1] != '!')
                && !node.Text.StartsWith("_xlpm.", StringComparison.OrdinalIgnoreCase)
                && bindings.Any(binding => binding.Shadows(node.Text, offset, node.Text.Length))) {
                result.Append("_xlpm.").Append(node.Text);
                changed = true;
            } else if (groupsValues && node is ExcelFormulaNameSyntax etaName
                && (offset == 0 || formula[offset - 1] != '!')
                && Array.Exists(ExcelSheet.GroupAggregationEtaFunctions, name => name.Equals(etaName.Name.Trim(), StringComparison.OrdinalIgnoreCase))) {
                result.Append("_xleta.").Append(node.Text);
                changed = true;
            } else {
                if (node is ExcelFormulaFunctionSyntax function
                    && (offset == 0 || formula[offset - 1] != '!')
                    && StoragePrefix(function.Name, qualifyArrayFunctions) is string prefix) {
                    result.Append(prefix);
                    changed = true;
                }
                result.Append(node.Text);
            }
            offset += node.Text.Length;
        }
        return changed ? result.ToString() : formula;
    }

    private static bool MayContainFunction(string formula, string[] functions) {
        foreach (string name in functions)
            if (formula.IndexOf(name, StringComparison.OrdinalIgnoreCase) >= 0) return true;
        return false;
    }

    private static string? StoragePrefix(string function, bool qualifyArrayFunctions) {
        foreach (string name in QualifiedFutureFunctions)
            if (function.Equals(name, StringComparison.OrdinalIgnoreCase)) return "_xlfn.";
        if (qualifyArrayFunctions) {
            foreach (string name in QualifiedArrayFunctions) {
                if (function.Equals(name, StringComparison.OrdinalIgnoreCase))
                    return name == "SORT" || name == "FILTER" ? "_xlfn._xlws." : "_xlfn.";
            }
        }
        return null;
    }
}
