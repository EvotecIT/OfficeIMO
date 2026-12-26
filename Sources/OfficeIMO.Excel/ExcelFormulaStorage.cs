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
        "FORECAST.ETS.SEASONALITY", "FORECAST.ETS.STAT", "VSTACK", "HSTACK", "TEXTSPLIT", "SORTBY",
        "CHISQ.DIST", "CHISQ.DIST.RT", "CHISQ.INV", "CHISQ.INV.RT", "FIELDVALUE", "FILTERXML",
        "NORM.DIST", "NORM.INV", "NORM.S.DIST", "NORM.S.INV", "PQSOURCE", "PYTHON_STR", "PYTHON_TYPE",
        "PYTHON_TYPENAME", "QUERYSTRING", "T.DIST", "T.DIST.2T", "T.DIST.RT", "T.INV", "T.INV.2T", "WEBSERVICE"
    };
    private static readonly string[] QualifiedArrayFunctions = { "SEQUENCE", "UNIQUE", "SORT", "FILTER", "PY" };

    /// <summary>Prefixes qualified future-function calls while preserving literals, references, and authored prefixes.</summary>
    /// <param name="formula">The formula text.</param>
    /// <param name="qualifyArrayFunctions">Whether to prefix the functions that spill.</param>
    /// <param name="definedName">Gives the text of a name the workbook defines, which wins over a function spelled like it.
    /// Null for imported text, where a bare name in place of a lambda is always a name.</param>
    internal static string PrepareForXlsx(string formula, bool qualifyArrayFunctions = false, Func<string, string?>? definedName = null) {
        if (formula.IndexOf('@') >= 0) formula = StoreIntersections(formula);
        bool containsSpillMarker = formula.IndexOf('#') >= 0;
        if (!containsSpillMarker) {
            // Function names, LET and LAMBDA bindings and GROUPBY aggregation names all belong to calls, so a formula
            // without one keeps its spelling. Most cell formulas are plain arithmetic, written once per cell.
            if (formula.IndexOf('(') < 0) return formula;
            if (!MayContainFunction(formula, QualifiedFutureFunctions)
                && (!qualifyArrayFunctions || !MayContainFunction(formula, QualifiedArrayFunctions))) return formula;
        }
        return Qualify(formula, qualifyArrayFunctions, containsSpillMarker, definedName);
    }

    /// <summary>
    /// The formula as Excel shows it: without the storage prefixes, with <c>#</c> for a spill reference and <c>@</c> for
    /// implicit intersection.
    /// </summary>
    internal static string ToDisplayText(string formula) {
        if (formula.IndexOf("_xl", StringComparison.OrdinalIgnoreCase) < 0) return formula;
        var result = new StringBuilder(formula.Length);
        int offset = 0, copied = 0;
        foreach (ExcelFormulaSyntaxNode node in ExcelFormulaSyntaxTree.Parse(formula).Nodes) {
            int start = offset;
            offset += node.Text.Length;
            if (start < copied || node is not (ExcelFormulaFunctionSyntax or ExcelFormulaNameSyntax)) continue;
            string text = node.Text;
            int prefix = 0;
            foreach (string stored in StoredPrefixes)
                if (string.Compare(text, prefix, stored, 0, stored.Length, StringComparison.OrdinalIgnoreCase) == 0) prefix += stored.Length;
            if (prefix == 0) continue;
            result.Append(formula, copied, start - copied);
            copied = start + prefix;
            if (text.StartsWith("_xlop.", StringComparison.OrdinalIgnoreCase)) {
                result.Append('[').Append(text, prefix, text.Length - prefix).Append(']');
                copied = offset;
                continue;
            }
            // A LET or LAMBDA name may be spelled like one of these wrappers.
            if (node is not ExcelFormulaFunctionSyntax || !text.StartsWith("_xlfn.", StringComparison.OrdinalIgnoreCase)) continue;
            string name = text.Substring(prefix).TrimEnd();
            bool anchor = name.Equals("ANCHORARRAY", StringComparison.OrdinalIgnoreCase);
            if (!anchor && !name.Equals("SINGLE", StringComparison.OrdinalIgnoreCase)) continue;
            int open = formula.IndexOf('(', copied), close = open < 0 ? -1 : FindClosingParenthesis(formula, open);
            if (close < 0) continue;
            string operand = ToDisplayText(formula.Substring(open + 1, close - open - 1));
            if (anchor) result.Append(operand).Append('#');
            else if (IsSingleOperand(operand)) result.Append('@').Append(operand);
            else result.Append("@(").Append(operand).Append(')');
            copied = close + 1;
        }
        return copied == 0 ? formula : result.Append(formula, copied, formula.Length - copied).ToString();
    }

    /// <summary>Whether the operator in front of an operand applies to all of it without parentheses.</summary>
    private static bool IsSingleOperand(string operand) {
        string value = operand.TrimStart('-', '+');
        return value.StartsWith("(", StringComparison.Ordinal) && FindClosingParenthesis(value, 0) == value.Length - 1
            || ExcelFormulaExpressionParser.TryParseFunctionCall(value, out _) || ExcelReference.TryParse(value.TrimEnd('#'), out _)
            || ExcelFormulaExpressionParser.TryParseTextLiteral(value, out _)
            || double.TryParse(value, System.Globalization.NumberStyles.AllowDecimalPoint | System.Globalization.NumberStyles.AllowExponent, System.Globalization.CultureInfo.InvariantCulture, out _);
    }

    private static readonly string[] StoredPrefixes = { "_xlfn.", "_xlws.", "_xlpm.", "_xlop.", "_xleta." };

    internal static int FindClosingParenthesis(string formula, int open) {
        int depth = 0, offset = 0;
        foreach (ExcelFormulaSyntaxNode node in ExcelFormulaSyntaxTree.Parse(formula).Nodes) {
            if (node is ExcelFormulaTextSyntax) {
                for (int index = Math.Max(0, open - offset); index < node.Text.Length; index++) {
                    if (node.Text[index] == '(') depth++;
                    else if (node.Text[index] == ')' && --depth == 0) return offset + index;
                }
            }
            offset += node.Text.Length;
        }
        return -1;
    }

    /// <summary>Writes the implicit intersection operator as the call to SINGLE that files store.</summary>
    private static string StoreIntersections(string formula) {
        // The last operator has no other in its operand, so working backwards leaves complete operands to wrap.
        for (int position = formula.Length; position > 0 && formula.Length <= 8192;) {
            position = formula.LastIndexOf('@', position - 1);
            if (position < 0) break;
            int previous = position - 1;
            while (previous >= 0 && char.IsWhiteSpace(formula[previous])) previous--;
            if (previous >= 0 && "=(,;+-*/^&<>".IndexOf(formula[previous]) < 0) continue;
            IReadOnlyList<ExcelFormulaSyntaxNode> nodes = ExcelFormulaSyntaxTree.Parse(formula).Nodes;
            if (!IsInText(nodes, position)) continue;
            int start = position + 1;
            while (start < formula.Length && char.IsWhiteSpace(formula[start])) start++;
            int end = FindOperandEnd(formula, nodes, start);
            if (end < 0) continue;
            formula = formula.Substring(0, position) + "_xlfn.SINGLE(" + formula.Substring(start, end - start) + ")" + formula.Substring(end);
        }
        return formula;
    }

    // Quoted text, sheet names and the row marker of a table reference can hold the same character.
    private static bool IsInText(IReadOnlyList<ExcelFormulaSyntaxNode> nodes, int position) {
        int offset = 0;
        foreach (ExcelFormulaSyntaxNode node in nodes) {
            if (position < offset + node.Text.Length) return node is ExcelFormulaTextSyntax;
            offset += node.Text.Length;
        }
        return false;
    }

    /// <summary>The end of the reference, name, call, group or literal at a position, with the range operators that extend it.</summary>
    private static int FindOperandEnd(string formula, IReadOnlyList<ExcelFormulaSyntaxNode> nodes, int start) {
        while (true) {
            if (start >= formula.Length) return -1;
            int end = -1, offset = 0;
            if (formula[start] == '(') {
                end = FindClosingParenthesis(formula, start) + 1;
            } else if (formula[start] == '{') {
                bool quoted = false;
                for (end = start; end < formula.Length && (quoted || formula[end] != '}'); end++) quoted ^= formula[end] == '"';
                if (end++ == formula.Length) return -1;
            } else {
                foreach (ExcelFormulaSyntaxNode node in nodes) {
                    if (offset == start && node is not ExcelFormulaTextSyntax) {
                        end = offset + node.Text.Length;
                        if (node is ExcelFormulaFunctionSyntax) end = FindClosingParenthesis(formula, formula.IndexOf('(', end)) + 1;
                        break;
                    }
                    offset += node.Text.Length;
                }
                if (end < 0) {
                    end = start;
                    while (end < formula.Length && (char.IsDigit(formula[end]) || formula[end] == '.')) end++;
                    if (end == start) return -1;
                    int exponent = end + 1;
                    if (exponent < formula.Length && formula[end] is 'E' or 'e') {
                        if (formula[exponent] is '+' or '-') exponent++;
                        int digits = exponent;
                        while (exponent < formula.Length && char.IsDigit(formula[exponent])) exponent++;
                        if (exponent > digits) end = exponent;
                    }
                }
            }
            if (end <= start) return -1;
            // The arguments of a lambda that is called in place, as in LAMBDA(x,x)(1).
            while (formula[end - 1] == ')' && end < formula.Length && formula[end] == '(') {
                int close = FindClosingParenthesis(formula, end);
                if (close < 0) return -1;
                end = close + 1;
            }
            if (end < formula.Length && formula[end] == '#') end++;
            int colon = end;
            while (colon < formula.Length && char.IsWhiteSpace(formula[colon])) colon++;
            if (colon >= formula.Length || formula[colon] != ':') return end;
            start = colon + 1;
            while (start < formula.Length && char.IsWhiteSpace(formula[start])) start++;
        }
    }

    // Kept apart from PrepareForXlsx: its lambdas capture locals, and the closure they share would otherwise be
    // allocated on every call, including those that return the formula unchanged.
    private static string Qualify(string formula, bool qualifyArrayFunctions, bool containsSpillMarker, Func<string, string?>? definedName) {
        ExcelFormulaSyntaxTree syntax = ExcelFormulaSyntaxTree.Parse(formula);
        IReadOnlyList<ExcelSheet.FormulaLexicalBinding> bindings = ExcelSheet.GetFormulaLexicalBindings(formula);
        // GROUPBY, PIVOTBY and the functions that call a lambda take bare function names, which Excel stores as eta-reduced lambdas.
        bool takesFunctions = MayContainFunction(formula, FunctionsTakingFunctions);
        var result = new StringBuilder(formula.Length + 6);
        bool changed = false;
        int offset = 0;
        var calls = takesFunctions ? new List<(string? Function, int Argument)>() : null;
        string? pendingFunction = null;
        int braceDepth = 0;
        foreach (ExcelFormulaSyntaxNode node in syntax.Nodes) {
            if (calls != null) {
                if (node is ExcelFormulaFunctionSyntax called) {
                    pendingFunction = called.Name;
                } else if (node is ExcelFormulaTextSyntax) {
                    TrackCalls(node.Text, calls, ref pendingFunction, ref braceDepth);
                } else {
                    pendingFunction = null;
                }
            }
            if (containsSpillMarker && node is ExcelFormulaReferenceSyntax reference
                && reference.Reference.Kind == ExcelReferenceKind.Cell && node.Text.EndsWith("#", StringComparison.Ordinal)) {
                result.Append("_xlfn.ANCHORARRAY(").Append(node.Text, 0, node.Text.Length - 1).Append(')');
                changed = true;
            } else if (bindings.Count != 0 && node is ExcelFormulaStructuredReferenceSyntax && node.Text[0] == '['
                && bindings.Any(binding => binding.DeclarationStart == offset && binding.DeclarationEnd == offset + node.Text.Length)) {
                result.Append("_xlop.").Append(node.Text, 1, node.Text.Length - 2);
                changed = true;
            } else if (bindings.Count != 0 && (node is ExcelFormulaNameSyntax || node is ExcelFormulaFunctionSyntax)
                && (offset == 0 || formula[offset - 1] != '!')
                && !node.Text.StartsWith("_xlpm.", StringComparison.OrdinalIgnoreCase)
                && !node.Text.StartsWith("_xlop.", StringComparison.OrdinalIgnoreCase)
                && bindings.Any(binding => binding.Shadows(node.Text, offset, node.Text.Length))) {
                result.Append("_xlpm.").Append(node.Text);
                changed = true;
            } else if (calls != null && node is ExcelFormulaNameSyntax etaName
                && (offset == 0 || formula[offset - 1] != '!')
                && (InAggregationArgument(calls)
                    && Array.Exists(ExcelSheet.GroupAggregationEtaFunctions, name => name.Equals(etaName.Name.Trim(), StringComparison.OrdinalIgnoreCase))
                    && !ExcelSheet.IsLambdaText(definedName?.Invoke(etaName.Name.Trim()))
                    || definedName != null && IsLambdaArgument(calls, formula, offset + node.Text.Length)
                        && ExcelFormulaCapabilities.IsBuiltInFunction(etaName.Name.Trim())
                        && definedName(etaName.Name.Trim()) == null)) {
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

    // Follows the call nesting through the formula's punctuation: each '(' opens a call (or a plain group), each ','
    // outside an array constant moves to the next argument, and each ')' closes the innermost call.
    private static void TrackCalls(string text, List<(string? Function, int Argument)> calls, ref string? pendingFunction, ref int braceDepth) {
        foreach (char character in text) {
            if (character == '{') {
                braceDepth++;
            } else if (character == '}') {
                if (braceDepth > 0) braceDepth--;
            } else if (character == '(') {
                calls.Add((pendingFunction, 0));
            } else if (character == ')') {
                if (calls.Count > 0) calls.RemoveAt(calls.Count - 1);
            } else if (character == ',' && braceDepth == 0 && calls.Count > 0) {
                (string? function, int argument) = calls[calls.Count - 1];
                calls[calls.Count - 1] = (function, argument + 1);
            }
            if (!char.IsWhiteSpace(character)) pendingFunction = null;
        }
    }

    /// <summary>
    /// Whether the current position is the aggregation argument of GROUPBY (third) or PIVOTBY (fourth), directly or
    /// inside HSTACK or VSTACK calls there. Bare names elsewhere stay ordinary defined-name references.
    /// </summary>
    private static bool InAggregationArgument(List<(string? Function, int Argument)> calls) {
        for (int index = calls.Count - 1; index >= 0; index--) {
            string function = BareFunctionName(calls[index].Function);
            if (function == "GROUPBY") return calls[index].Argument == 2;
            if (function == "PIVOTBY") return calls[index].Argument == 3;
            if (function != "HSTACK" && function != "VSTACK") return false;
        }
        return false;
    }

    /// <summary>Whether a name that ends at a position is the last argument of a function that calls a lambda, as SUM in BYROW(A1:B9,SUM).</summary>
    private static bool IsLambdaArgument(List<(string? Function, int Argument)> calls, string formula, int end) {
        while (end < formula.Length && char.IsWhiteSpace(formula[end])) end++;
        return end < formula.Length && formula[end] == ')' && calls.Count > 0 && calls[calls.Count - 1].Argument > 0
            && BareFunctionName(calls[calls.Count - 1].Function) is "MAP" or "REDUCE" or "SCAN" or "BYROW" or "BYCOL" or "MAKEARRAY";
    }

    private static readonly string[] FunctionsTakingFunctions = {
        "GROUPBY", "PIVOTBY", "MAP", "REDUCE", "SCAN", "BYROW", "BYCOL", "MAKEARRAY"
    };

    private static string BareFunctionName(string? function) {
        if (function == null) return string.Empty;
        int dot = function.LastIndexOf('.');
        string bare = function.StartsWith("_xl", StringComparison.OrdinalIgnoreCase) && dot >= 0 ? function.Substring(dot + 1) : function;
        return bare.ToUpperInvariant();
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
                    return name is "SORT" or "FILTER" or "PY" ? "_xlfn._xlws." : "_xlfn.";
            }
        }
        return null;
    }
}
