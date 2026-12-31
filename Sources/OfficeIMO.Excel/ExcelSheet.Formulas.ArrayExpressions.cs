namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        // A private-use character, which no Excel name can contain, keeps these apart from the names a formula uses.
        private const string ElementNamePrefix = "\uE000";

        /// <summary>
        /// Whether a function takes a single value at this position, so that an array there makes Excel calculate the
        /// function once for every element. Functions whose ranges must stay whole list only their value positions.
        /// </summary>
        private static bool IsElementwiseArgument(string function, int index) {
            switch (function) {
                case "ABS": case "SIGN": case "INT": case "TRUNC": case "ROUND": case "ROUNDUP": case "ROUNDDOWN": case "MOD":
                case "CEILING": case "FLOOR": case "CEILING.MATH": case "FLOOR.MATH": case "CEILING.PRECISE": case "FLOOR.PRECISE":
                case "ISO.CEILING": case "EVEN": case "ODD": case "FACT": case "COMBIN": case "PERMUT":
                case "POWER": case "SQRT": case "EXP": case "LN": case "LOG": case "LOG10": case "RADIANS": case "DEGREES":
                case "BITAND": case "BITOR": case "BITXOR": case "BITLSHIFT": case "BITRSHIFT":
                case "LEFT": case "RIGHT": case "MID": case "LEN": case "TRIM": case "CLEAN": case "UPPER": case "LOWER": case "PROPER":
                case "SUBSTITUTE": case "REPLACE": case "FIND": case "SEARCH": case "EXACT": case "REPT": case "TEXT": case "VALUE":
                case "CHAR": case "CODE": case "UNICHAR": case "UNICODE": case "CONCATENATE": case "NUMBERVALUE":
                case "FIXED": case "DOLLAR": case "USDOLLAR":
                case "DATE": case "TIME": case "YEAR": case "MONTH": case "DAY": case "HOUR": case "MINUTE": case "SECOND":
                case "WEEKDAY": case "ISOWEEKNUM": case "DAYS": case "DAYS360": case "DATEDIF": case "DATEVALUE": case "TIMEVALUE":
                case "EDATE": case "EOMONTH": case "WEEKNUM": case "YEARFRAC": case "IFS": case "SWITCH":
                case "IFERROR": case "IFNA": case "NOT": case "ISBLANK": case "ISNUMBER": case "ISTEXT": case "ISLOGICAL":
                case "ISERROR": case "ISERR": case "ISNA":
                case "BASE": case "DECIMAL": case "ROMAN": case "ARABIC": case "COMBINA": case "PERMUTATIONA":
                case "MROUND": case "QUOTIENT": case "FACTDOUBLE": case "SQRTPI":
                case "DB": case "DDB": case "SLN": case "SYD": case "VDB": case "PV": case "FV": case "PMT": case "PPMT": case "IPMT":
                case "ISPMT": case "NPER": case "RATE": case "PDURATION": case "RRI": case "EFFECT": case "NOMINAL":
                case "CUMIPMT": case "CUMPRINC": case "DOLLARDE": case "DOLLARFR": case "TBILLEQ": case "TBILLPRICE": case "TBILLYIELD":
                case "COUPDAYBS": case "COUPDAYS": case "COUPDAYSNC": case "COUPNCD": case "COUPNUM": case "COUPPCD":
                case "DISC": case "INTRATE": case "RECEIVED": case "PRICE": case "PRICEDISC": case "PRICEMAT":
                case "YIELD": case "YIELDDISC": case "YIELDMAT": case "DURATION": case "MDURATION": case "ACCRINT": case "ACCRINTM":
                case "AMORDEGRC": case "AMORLINC": case "ODDFPRICE": case "ODDFYIELD": case "ODDLPRICE": case "ODDLYIELD":
                case "NORM.DIST": case "NORM.INV": case "NORM.S.DIST": case "NORM.S.INV": case "NORMDIST": case "NORMINV":
                case "NORMSDIST": case "NORMSINV": case "PHI": case "GAUSS": case "STANDARDIZE": case "FISHER": case "FISHERINV":
                case "T.DIST": case "T.DIST.2T": case "T.DIST.RT": case "T.INV": case "T.INV.2T": case "TDIST": case "TINV":
                case "CHISQ.DIST": case "CHISQ.DIST.RT": case "CHISQ.INV": case "CHISQ.INV.RT": case "CHIDIST": case "CHIINV":
                case "F.DIST": case "F.DIST.RT": case "F.INV": case "F.INV.RT": case "FDIST": case "FINV":
                case "BINOM.DIST": case "BINOM.DIST.RANGE": case "BINOM.INV": case "BINOMDIST": case "CRITBINOM":
                case "NEGBINOM.DIST": case "NEGBINOMDIST": case "HYPGEOM.DIST": case "HYPGEOMDIST": case "POISSON.DIST": case "POISSON":
                case "EXPON.DIST": case "EXPONDIST": case "LOGNORM.DIST": case "LOGNORMDIST": case "LOGNORM.INV": case "LOGINV":
                case "WEIBULL.DIST": case "WEIBULL": case "BETA.DIST": case "BETA.INV": case "BETADIST": case "BETAINV":
                case "GAMMA.DIST": case "GAMMA.INV": case "GAMMADIST": case "GAMMAINV":
                case "CONFIDENCE": case "CONFIDENCE.NORM": case "CONFIDENCE.T":
                case "ERF": case "ERF.PRECISE": case "ERFC": case "ERFC.PRECISE": case "DELTA": case "GESTEP": case "CONVERT":
                case "BESSELI": case "BESSELJ": case "BESSELK": case "BESSELY":
                    return true;
                case "FORECAST": case "FORECAST.LINEAR": case "NPV": case "XNPV": case "FVSCHEDULE":
                    return index == 0;
                case "FORECAST.ETS": case "FORECAST.ETS.CONFINT":
                    return index is not (1 or 2);
                case "FORECAST.ETS.SEASONALITY": case "FORECAST.ETS.STAT":
                    return index >= 2;
                case "IRR": case "TRIMMEAN":
                    return index == 1;
                case "MIRR": case "ZTEST": case "Z.TEST":
                    return index is 1 or 2;
                case "XIRR":
                    return index == 2;
                case "TTEST": case "T.TEST":
                    return index is 2 or 3;
                case "PROB":
                    return index >= 2;
                case "MATCH": case "XMATCH": case "LOOKUP": case "XLOOKUP": case "RANK": case "RANK.EQ": case "RANK.AVG": case "SUBTOTAL":
                    return index == 0;
                case "VLOOKUP": case "HLOOKUP":
                    return index is 0 or 2;
                case "WORKDAY": case "NETWORKDAYS":
                    return index is 0 or 1;
                case "WORKDAY.INTL": case "NETWORKDAYS.INTL":
                    return index is >= 0 and <= 2;
                case "TEXTBEFORE": case "TEXTAFTER":
                    // Several delimiters are alternatives for one search.
                    return index != 1;
                case "COUNTIF": case "SUMIF": case "AVERAGEIF": case "LARGE": case "SMALL":
                case "PERCENTILE": case "PERCENTILE.INC": case "PERCENTILE.EXC": case "QUARTILE": case "QUARTILE.INC": case "QUARTILE.EXC":
                    return index == 1;
                case "COUNTIFS":
                    return (index & 1) == 1;
                case "SUMIFS": case "AVERAGEIFS": case "MINIFS": case "MAXIFS":
                    return index > 0 && (index & 1) == 0;
                default:
                    return IsTrigonometryFunction(function) || IsIntegerRadixFunction(function)
                        // The sum and the product of complex numbers take whole ranges.
                        || IsComplexFunction(function) && function is not ("IMSUM" or "IMPRODUCT");
            }
        }

        /// <summary>
        /// Whether a function calculates each reference of a list on its own, as SUBTOTAL does when OFFSET gives one cell
        /// for every position. Other functions read such a list in ways that depend on the function.
        /// </summary>
        private static bool TakesReferenceList(string function, int index) {
            switch (function) {
                case "N": case "T": case "COUNTIF": case "COUNTBLANK": return index == 0;
                case "SUBTOTAL": return index > 0;
                case "SUMIF": case "AVERAGEIF": return index is 0 or 2;
                case "COUNTIFS": return (index & 1) == 0;
                case "SUMIFS": case "AVERAGEIFS": case "MINIFS": case "MAXIFS": return index == 0 || (index & 1) == 1;
                default: return false;
            }
        }

        /// <summary>Finds an OFFSET or INDIRECT call that a list of positions or texts turns into a list of references.</summary>
        private bool TryGetReferenceList(string expression, int depth, out ExcelFormulaFunctionCallSyntax call, out IReadOnlyList<string> tokens) {
            tokens = Array.Empty<string>();
            if (!ExcelFormulaExpressionParser.TryParseFunctionCall(expression, out ExcelFormulaFunctionCallSyntax? parsed)
                || parsed!.UpperName is not ("OFFSET" or "INDIRECT")) { call = null!; return false; }
            call = parsed;
            tokens = SplitFormulaArguments(call.Arguments, preserveEmpty: true);
            for (int index = call.UpperName == "OFFSET" ? 1 : 0; index < tokens.Count; index++)
                if (OperandYieldsArray(tokens[index], depth)) return true;
            return false;
        }

        private bool IsReferenceListArgument(string function, int index, string token, int depth = 0) =>
            TakesReferenceList(function, index) && TryGetReferenceList(token, depth, out _, out _);

        private bool HasReferenceList(string function, string arguments) {
            if (!TakesReferenceList(function, 0)) return false;
            return IsReferenceListArgument(function, 0, SplitFormulaArguments(arguments, preserveEmpty: true)[0]);
        }

        /// <summary>
        /// Whether a function makes one value of a range in this argument, as COUNTIF does with its range but not with its
        /// criteria: a range there gives a result for each cell.
        /// </summary>
        internal static bool ReducesRange(string function, int index) {
            switch (function) {
                // These take a reference, but give a result for each of its cells.
                case "ROW": case "COLUMN": case "N": case "T":
                    return false;
                case "GCD": case "LCM": case "XOR": case "CONCAT": case "TEXTJOIN": case "MODE.SNGL":
                case "STDEV.S": case "STDEV.P": case "VAR.S": case "VAR.P":
                    return true;
            }
            if (ExcelNativeFormulaOperandTypes.TakesRange(function, index)) return true;
            // Functions that go through some of their arguments cell by cell read the ranges in the others as a whole.
            return !IsElementwiseArgument(function, index) && (IsElementwiseArgument(function, 0) || IsElementwiseArgument(function, 1) || IsElementwiseArgument(function, 2))
                && function is not ("TEXTBEFORE" or "TEXTAFTER");
        }

        /// <summary>
        /// Whether an expression gives an array when Excel evaluates it for a function that accepts arrays. This reads
        /// the formula text, names and table layouts only; it calculates nothing.
        /// </summary>
        private bool YieldsArray(string expression, int depth = 0) {
            if (depth >= 32 || expression.Length == 0) return false;
            return GetArrayPlan(expression) is ScalarExpressionNode plan && YieldsArray(plan, depth);
        }

        private bool YieldsArray(ScalarExpressionNode node, int depth, bool isOperand = false) {
            if (node.Kind == ScalarExpressionNodeKind.Atom) return AtomYieldsArray(node.Text!, depth + 1, isOperand);
            isOperand |= node.Kind != ScalarExpressionNodeKind.Parentheses;
            if (node.Left != null && YieldsArray(node.Left, depth, isOperand)) return true;
            if (node.Steps == null) return false;
            foreach (ScalarExpressionStep step in node.Steps)
                if (step.Right != null && YieldsArray(step.Right, depth, isOperand)) return true;
            return false;
        }

        /// <summary>Whether an operand that takes one value gives an array: in an ordinary formula a range there gives one cell.</summary>
        private bool OperandYieldsArray(string expression, int depth) =>
            depth < 32 && expression.Length != 0 && GetArrayPlan(expression) is ScalarExpressionNode plan
                && YieldsArray(plan, depth, isOperand: true);

        private bool AtomYieldsArray(string text, int depth, bool isOperand) {
            if (text.Length == 0) return false;
            if (isOperand && t_formulaArrayMode == FormulaArrayMode.Ordinary && IsRangeOperand(text)) return false;
            if (text[0] == '{') return true;
            if (_formulaLexicalScope != null && TryGetLexicalValue(text, out FormulaLexicalValue lexical))
                return lexical.Reference is { } bounds
                    ? bounds.Top != bounds.Bottom || bounds.Left != bounds.Right
                    : lexical.Array?.Length > 1;
            if (TryGetSpillAnchorOperand(text, out _)) return true;
            if (ExcelFormulaExpressionParser.TryParseFunctionCall(text, out ExcelFormulaFunctionCallSyntax? call)) {
                string name = GetArrayFunctionName(call!.Name);
                if (name is "INDEX" or "OFFSET" or "INDIRECT" or "XLOOKUP" || ExcelFormulaCapabilities.IsArrayFunction(name)
                    || IsTrimRangeFunction(name)) return true;
                IReadOnlyList<string> tokens = SplitFormulaArguments(call.Arguments, preserveEmpty: true);
                if (name == "IF" && tokens.Count > 0 && HasIntersectedCondition(tokens[0])) {
                    using var intersected = new FormulaArrayModeScope(FormulaArrayMode.Ordinary);
                    return tokens.Skip(1).Any(token => YieldsArray(token, depth));
                }
                bool ordinary = t_formulaArrayMode == FormulaArrayMode.Ordinary;
                if (ordinary && name is "ROW" or "COLUMN") return false;
                bool anyArgument = name is "IF" or "CHOOSE" or "ROW" or "COLUMN" || IsSupportedArrayCall(text);
                bool wholeRanges = IsInformationProjection(name);
                for (int index = 0; index < tokens.Count; index++)
                    if ((anyArgument || IsElementwiseArgument(name, index))
                        && (wholeRanges ? YieldsArray(tokens[index], depth) : OperandYieldsArray(tokens[index], depth))
                        || IsReferenceListArgument(name, index, tokens[index], depth)) return true;
                return false;
            }
            if (text.IndexOf('(') >= 0) return text[0] != '(' && HasReferenceOperator(text);
            // A span of sheets is an argument of a few aggregates, not an array.
            if (MayBeDirectFormulaSheetSpan(text) && ExcelReference.TryParse(text, out ExcelReference? span)
                && ExcelReference.TryGetThreeDimensionalSheetRange(span!.Qualifier, out _, out _)) return false;
            FormulaReferenceSyntax syntax = GetFormulaReferenceSyntax(text);
            if (syntax.IsRange) return syntax.R1 != syntax.R2 || syntax.C1 != syntax.C2;
            if (syntax.CellRow > 0 || syntax.IsShape) return false;
            if (text.IndexOf(':') >= 0 && TryParseQualifiedFormulaWholeRange(text, null, out _, out _, out _, out _, out _, out _)) return true;
            if (text.IndexOf('[') >= 0) {
                FormulaArgumentValue previousError = _formulaReferenceError;
                int? currentRow = _formulaEvaluationCellReference != null
                    && TryParseCellReference(_formulaEvaluationCellReference, out int row, out _) ? row : null;
                bool resolved = TryResolveTableReferenceRange(text, currentRow, out _, out int r1, out int c1, out int r2, out int c2)
                    || TryResolveUnqualifiedTableReferenceRange(text, currentRow, out _, out r1, out c1, out r2, out c2);
                _formulaReferenceError = previousError;
                return resolved && (r1 != r2 || c1 != c2);
            }
            return TrySplitQualifiedReference(text, out _, out string definedName) && IsFormulaDefinedNameToken(definedName)
                && DefinedNameYieldsArray(text, depth);
        }

        /// <summary>Whether a name, range or spill in an ordinary formula stands for cells rather than an array of values.</summary>
        private bool IsRangeOperand(string text) {
            if (text.Length == 0 || text[0] == '{') return false;
            if (_formulaLexicalScope != null && TryGetLexicalValue(text, out FormulaLexicalValue lexical)) return lexical.Reference.HasValue || lexical.Array != null;
            FormulaReferenceSyntax syntax = GetFormulaReferenceSyntax(text);
            if (syntax.IsRange || syntax.CellRow > 0) return true;
            return MayBeRange(text) && TryResolveFormulaRangeReferenceWithError(text, out _, out _, out _, out _, out _, out _);
        }

        // A range below the used part of its sheet is read as one blank cell, so a blank needs a look at the reference.
        private bool HasRangeWhereOneValueBelongs(IReadOnlyList<string> tokens, IReadOnlyList<FormulaArgumentValue> values) {
            if (values.Count > tokens.Count) return true;
            if (values.All(value => value.HasValue)) return false;
            foreach (string token in tokens)
                if (TryResolveFormulaRangeReferenceWithError(token, out _, out int top, out int left, out int bottom, out int right, out _)
                    && (top != bottom || left != right)) return true;
            return false;
        }

        private bool DefinedNameYieldsArray(string token, int depth) {
            if (!TryGetDefinedNameReference(GetFormulaDefinedNameCatalog(), token, out ExcelSheet sheet, out string definition, out _)) return false;
            FormulaLexicalScope? previous = sheet._formulaLexicalScope;
            sheet._formulaLexicalScope = null;
            // Excel evaluates the formula of a name as an array formula.
            using var arrayFormula = new FormulaArrayModeScope(FormulaArrayMode.ArrayFormula);
            try { return sheet.YieldsArray(definition, depth); }
            finally { sheet._formulaLexicalScope = previous; }
        }

        private bool HasElementwiseArray(string function, IReadOnlyList<string> tokens) {
            for (int index = 0; index < tokens.Count; index++)
                if (IsElementwiseArgument(function, index) && YieldsArray(tokens[index])
                    || IsReferenceListArgument(function, index, tokens[index])) return true;
            return false;
        }

        /// <summary>What a function makes of a range of several cells in an argument that takes one value.</summary>
        private enum ElementRangeUse { EachCell, ValueError, Unknown }

        /// <summary>
        /// Functions that came from an add-in calculate every element of an array but refuse a range of several cells.
        /// Where no workbook calculated by Excel shows the result, the formula stays uncalculated.
        /// </summary>
        private static ElementRangeUse GetElementRangeUse(string function, int index) {
            switch (function) {
                case "EDATE": case "EOMONTH": case "WEEKNUM": case "YEARFRAC": case "WORKDAY": case "NETWORKDAYS":
                case "EFFECT": case "NOMINAL": case "CUMIPMT": case "CUMPRINC": case "XIRR": case "XNPV":
                case "DISC": case "INTRATE": case "RECEIVED": case "TBILLEQ": case "TBILLPRICE": case "TBILLYIELD":
                case "MROUND": case "FACTDOUBLE": case "SQRTPI": case "CONVERT": case "DELTA": case "GESTEP":
                case "ERF": case "ERF.PRECISE": case "ERFC": case "ERFC.PRECISE":
                case "BESSELI": case "BESSELJ": case "BESSELK": case "BESSELY": case "HEX2BIN": case "HEX2DEC": case "HEX2OCT":
                    return ElementRangeUse.ValueError;
                case "WORKDAY.INTL": case "NETWORKDAYS.INTL":
                    return index == 2 ? ElementRangeUse.EachCell : ElementRangeUse.Unknown;
                case "COUPDAYBS": case "COUPDAYS": case "COUPDAYSNC": case "COUPNCD": case "COUPNUM": case "COUPPCD":
                case "PRICE": case "PRICEDISC": case "PRICEMAT": case "YIELD": case "YIELDDISC": case "YIELDMAT":
                case "DURATION": case "MDURATION": case "DOLLARDE": case "DOLLARFR": case "FVSCHEDULE": case "QUOTIENT": case "BASE": case "COMBINA":
                    return ElementRangeUse.Unknown;
                default:
                    if (IsComplexFunction(function)) return ElementRangeUse.ValueError;
                    return IsOddSecurityFunction(function) || IsIntegerRadixFunction(function) ? ElementRangeUse.Unknown : ElementRangeUse.EachCell;
            }
        }

        private bool IsSeveralCells(string token) {
            token = StripReferenceParentheses(token);
            return MayBeRange(token)
                && TryResolveFormulaRangeReferenceWithError(token, out _, out int top, out int left, out int bottom, out int right, out _)
                && (top != bottom || left != right);
        }

        /// <summary>Calculates a function once for every element its array arguments give, repeating single rows and columns.</summary>
        private bool TryEvaluateElementwiseCall(string name, string function, IReadOnlyList<string> tokens, int depth,
            out FormulaArrayValue array) {
            array = null!;
            for (int index = 0; index < tokens.Count; index++) {
                if (!IsElementwiseArgument(function, index)) continue;
                ElementRangeUse use = GetElementRangeUse(function, index);
                if (use == ElementRangeUse.EachCell || !IsSeveralCells(tokens[index])) continue;
                if (use == ElementRangeUse.Unknown) return false;
                array = ArrayError("#VALUE!");
                return CanEvaluateArguments(tokens, 0, depth);
            }
            var inputs = new List<(string Name, FormulaArrayValue Values)>();
            var arguments = new string[tokens.Count];
            int rows = 1, columns = 1;
            bool scalar = true;
            for (int index = 0; index < arguments.Length; index++) {
                arguments[index] = tokens[index];
                string elementName = ElementNamePrefix + index.ToString(System.Globalization.CultureInfo.InvariantCulture);
                if (TakesReferenceList(function, index)
                    && TryGetReferenceList(tokens[index], 0, out ExcelFormulaFunctionCallSyntax list, out IReadOnlyList<string> listTokens)) {
                    var positions = listTokens.ToArray();
                    for (int position = list.UpperName == "OFFSET" ? 1 : 0; position < positions.Length; position++) {
                        if (!OperandYieldsArray(positions[position], 0)) continue;
                        string positionName = elementName + "_" + position.ToString(System.Globalization.CultureInfo.InvariantCulture);
                        if (!AddInput(positions[position], positionName)) return false;
                        positions[position] = positionName;
                    }
                    arguments[index] = list.Name + "(" + string.Join(",", positions) + ")";
                } else if (IsElementwiseArgument(function, index) && YieldsArray(tokens[index])) {
                    if (!AddInput(tokens[index], elementName)) return false;
                    arguments[index] = elementName;
                }
            }

            bool AddInput(string token, string inputName) {
                if (!TryEvaluateArrayOperand(token, depth + 1, out FormulaArrayValue input)
                    || input.StoredValues.Any(value => value.IsUnresolvedFormula)) return false;
                scalar &= input.IsScalarArgument;
                rows = Math.Max(rows, input.Rows);
                columns = Math.Max(columns, input.Columns);
                inputs.Add((inputName, input));
                return true;
            }
            // SUMPRODUCT(IFERROR(A1:A3,0)) needs an array formula in Excel.
            if (!scalar && t_formulaArrayMode == FormulaArrayMode.ArrayArgument && function is "IFERROR" or "IFNA"
                && HasIntersectedCondition(tokens[0])) return false;
            if (!TryGetFormulaRangeCellCount(1, 1, rows, columns, out _)) return false;

            int storedRows = 1;
            foreach (var input in inputs) storedRows = Math.Max(storedRows, input.Values.GetStoredRows(rows));
            // These read their whole ranges again for every element.
            if (!IsElementwiseArgument(function, 0) || !IsElementwiseArgument(function, 1))
                if (storedRows * (long)columns > MaxFormulaArrayCells) return false;
            FormulaLexicalScope? previous = _formulaLexicalScope;
            var scope = new FormulaLexicalScope(previous);
            // A calculated argument that is the same for every element, as SUM(B:B) in POWER(A1:A9,SUM(B:B)), is worked out once.
            if (storedRows * (long)columns > 1) {
                FormulaArgumentValue previousError = _formulaReferenceError;
                for (int index = 0; index < arguments.Length; index++) {
                    if (!ReferenceEquals(arguments[index], tokens[index]) || !IsElementwiseArgument(function, index)
                        || !ExcelFormulaExpressionParser.TryParseFunctionCall(tokens[index], out _)) continue;
                    if (TryResolveFormulaArgument(tokens[index], out FormulaArgumentValue constant) && constant.HasValue && !constant.IsUnresolvedFormula) {
                        arguments[index] = ElementNamePrefix + index.ToString(System.Globalization.CultureInfo.InvariantCulture);
                        scope.Bindings[arguments[index]] = new FormulaLexicalValue(constant);
                    }
                    _formulaReferenceError = previousError;
                }
            }
            int textBudget = ArrayOperatorTextBudget;
            string calculation = name + "(" + string.Join(",", arguments) + ")";
            var results = new FormulaArgumentValue[storedRows * columns];
            _formulaLexicalScope = scope;
            try {
                for (int index = 0; index < results.Length; index++) {
                    bool complete = true;
                    foreach (var input in inputs) {
                        complete &= TryGetArrayOperatorOperand(input.Values, index / columns, index % columns, out FormulaArgumentValue element);
                        scope.Bindings[input.Name] = new FormulaLexicalValue(element);
                    }
                    if (!complete) { results[index] = FormulaArgumentValue.Error("#N/A"); continue; }
                    if (!TryEvaluateFormulaValue(calculation, out FormulaArgumentValue result, allowScalarExpression: false)
                        || result.IsUnresolvedFormula
                        || !result.Number.HasValue && (textBudget -= result.Text?.Length ?? 0) < 0) return false;
                    // IFS and SWITCH hand on an empty cell as IF does. Other functions give zero for one.
                    results[index] = result.HasValue || function is "IFS" or "SWITCH" ? result.AsScalarValue() : FormulaArgumentValue.FromNumber(0);
                }
            } finally {
                _formulaLexicalScope = previous;
            }
            array = new FormulaArrayValue(rows, columns, results, isScalarArgument: scalar);
            return true;
        }

        /// <summary>ROW or COLUMN of a range: the number of each of its rows or columns.</summary>
        private bool TryEvaluateReferencePositions(bool rows, string arguments, out FormulaArrayValue array) {
            array = null!;
            IReadOnlyList<string> tokens = SplitFormulaArguments(arguments, preserveEmpty: true);
            if (tokens.Count != 1 || !TryResolveFormulaRangeReference(tokens[0], out _, out int r1, out int c1, out int r2, out int c2)) return false;
            int first = rows ? r1 : c1, count = rows ? r2 - r1 + 1 : c2 - c1 + 1;
            var values = new FormulaArgumentValue[count];
            for (int index = 0; index < count; index++) values[index] = FormulaArgumentValue.FromNumber(first + index);
            array = new FormulaArrayValue(rows ? count : 1, rows ? 1 : count, values, isScalarArgument: count == 1);
            return true;
        }
    }
}
