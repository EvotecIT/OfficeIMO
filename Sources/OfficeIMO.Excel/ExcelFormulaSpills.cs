namespace OfficeIMO.Excel {
    /// <summary>
    /// Finds whether Excel stores a formula as a dynamic array formula because of the functions in it that return arrays.
    /// It does when such an array is the formula's result, or meets an operator or an argument that takes one value, which
    /// an ordinary formula would read as <c>@UNIQUE(...)</c>. An array given to an argument that takes arrays, as in
    /// <c>SUM(UNIQUE(A1:A9))</c>, leaves the formula an ordinary one.
    /// </summary>
    internal sealed class ExcelFormulaSpills {
        // Excel nests 64 calls; parentheses beyond this are left to it.
        private const int MaximumDepth = 128;

        private static readonly HashSet<string> SpillingFunctions = new(StringComparer.OrdinalIgnoreCase) {
            "UNIQUE", "SORT", "SORTBY", "FILTER", "SEQUENCE", "RANDARRAY", "VSTACK", "HSTACK", "TEXTSPLIT", "TAKE", "DROP",
            "CHOOSECOLS", "CHOOSEROWS", "MAP", "SCAN", "REDUCE", "BYROW", "BYCOL", "MAKEARRAY", "TOCOL", "TOROW", "WRAPROWS", "WRAPCOLS",
            "EXPAND", "TRIMRANGE", "GROUPBY", "PIVOTBY"
        };

        // Functions of the first worksheet versions are in the native operand table; these take arrays in every argument.
        private static readonly HashSet<string> ArrayArguments = new(StringComparer.OrdinalIgnoreCase) {
            "SORT", "SORTBY", "FILTER", "VSTACK", "HSTACK", "CHOOSECOLS", "CHOOSEROWS", "MAP", "SCAN", "REDUCE", "BYROW", "BYCOL",
            "GROUPBY", "PIVOTBY", "TYPE", "XOR", "CONCAT", "TEXTJOIN", "ARRAYTOTEXT", "GCD", "LCM", "MULTINOMIAL", "STDEV.S", "STDEV.P",
            "VAR.S", "VAR.P", "SKEW.P", "MODE.SNGL", "MODE.MULT", "COVARIANCE.P", "COVARIANCE.S", "CHISQ.TEST", "F.TEST",
            "IMSUM", "IMPRODUCT", "PERCENTOF"
        };

        private static readonly HashSet<string> FirstArrayArgument = new(StringComparer.OrdinalIgnoreCase) {
            "UNIQUE", "TAKE", "DROP", "TOCOL", "TOROW", "WRAPROWS", "WRAPCOLS", "EXPAND", "TRIMRANGE", "INDEX", "PERCENTILE.INC",
            "PERCENTILE.EXC", "QUARTILE.INC", "QUARTILE.EXC", "PERCENTRANK.INC", "PERCENTRANK.EXC", "Z.TEST"
        };

        // Functions that pass an array they are given on to their result.
        private static readonly HashSet<string> ArrayResults = new(StringComparer.OrdinalIgnoreCase) {
            "TRANSPOSE", "MMULT", "MINVERSE", "FREQUENCY", "MODE.MULT", "LINEST", "LOGEST", "TREND", "GROWTH", "XLOOKUP"
        };

        private readonly string _formula;
        private readonly Func<string, string?>? _definedName;
        private readonly Dictionary<string, bool> _names = new(StringComparer.OrdinalIgnoreCase);
        private int _position;
        private bool _meetsSingleValue;
        private bool _unreadable;

        private ExcelFormulaSpills(string formula, Func<string, string?>? definedName) {
            _formula = formula;
            _definedName = definedName;
        }

        /// <summary>Whether a newer function gives several values.</summary>
        internal static bool ReturnsArray(string function) => SpillingFunctions.Contains(function) || function is "MODE.MULT" or "MUNIT" or "STOCKHISTORY" or "IMPORTTEXT" or "IMPORTCSV";

        /// <param name="formula">The formula text.</param>
        /// <param name="definedName">Gives the text of a name the workbook defines, to find calls of a LAMBDA saved as a name.</param>
        internal static bool IsDynamicArrayFormula(string formula, Func<string, string?>? definedName = null) {
            if (!MayReturnArray(formula, definedName)) return false;
            var reader = new ExcelFormulaSpills(formula, definedName);
            while (reader._position < formula.Length && (char.IsWhiteSpace(formula[reader._position]) || formula[reader._position] == '=')) {
                reader._position++;
            }
            bool array = reader.ReadExpression(0);
            return !reader._unreadable && reader._position >= formula.Length && (array || reader._meetsSingleValue);
        }

        // Most formulas call none of these functions and no LAMBDA, which the names before the parentheses show.
        private static bool MayReturnArray(string formula, Func<string, string?>? definedName) {
            for (int open = formula.IndexOf('('); open >= 0; open = formula.IndexOf('(', open + 1)) {
                int end = open;
                while (end > 0 && char.IsWhiteSpace(formula[end - 1])) end--;
                int start = end;
                while (start > 0 && char.IsLetter(formula[start - 1])) start--;
                // The names have three to ten letters.
                if (end - start is >= 3 and <= 10) {
                    string name = formula.Substring(start, end - start);
                    if (SpillingFunctions.Contains(name) || name.Equals("LAMBDA", StringComparison.OrdinalIgnoreCase)) return true;
                }
                while (start > 0 && IsNamePart(formula[start - 1])) start--;
                if (start == end) continue;
                if (FollowsSheetName(formula, start) || IsNamedLambda(formula.Substring(start, end - start), definedName)) return true;
            }
            return false;
        }

        /// <summary>Reads up to the comma or parenthesis that ends an expression and returns whether it gives an array.</summary>
        private bool ReadExpression(int depth) {
            if (depth > MaximumDepth) _unreadable = true;
            bool array = false, calculates = false, intersects = false;
            while (!_unreadable && _position < _formula.Length) {
                char current = _formula[_position];
                bool operand = false;
                if (current is ',' or ')') break;
                if (current is '"' or '\'') {
                    SkipQuoted(current);
                } else if (current == '[') {
                    SkipBrackets();
                } else if (current == '{') {
                    SkipConstant();
                } else if (current == '(') {
                    foreach (bool part in ReadArguments(depth)) operand |= part;
                    array |= operand && !intersects;
                    intersects = false;
                } else if (char.IsDigit(current) || current == '.') {
                    SkipNumber();
                } else if (current == '#' && _position + 1 < _formula.Length && char.IsLetter(_formula[_position + 1])) {
                    SkipError();
                } else if (IsNameStart(current)) {
                    array |= ReadName(depth) && !intersects;
                    intersects = false;
                } else {
                    if (current == '@') intersects = true;
                    else if (current is '+' or '-' or '*' or '/' or '^' or '&' or '=' or '<' or '>' or '%') calculates = true;
                    _position++;
                }
            }

            _meetsSingleValue |= array && calculates;
            return array;
        }

        private List<bool> ReadArguments(int depth) {
            var arguments = new List<bool>();
            do {
                _position++;
                arguments.Add(ReadExpression(depth + 1));
            } while (_position < _formula.Length && _formula[_position] == ',');
            if (_position++ >= _formula.Length) _unreadable = true;
            return arguments;
        }

        private bool ReadName(int depth) {
            bool qualified = _position > 0 && _formula[_position - 1] == '!';
            bool onSheet = FollowsSheetName(_formula, _position);
            string name = ReadPlainName();
            int end = _position, next = end;
            while (next < _formula.Length && char.IsWhiteSpace(_formula[next])) next++;
            // A sheet name and a function are not the LET name spelled like them.
            qualified |= _position < _formula.Length && _formula[_position] == '!';
            bool called = next < _formula.Length && _formula[next] == '(';
            bool known = _names.TryGetValue(name, out bool array) && !qualified && !(called && ExcelFormulaCapabilities.IsBuiltInFunction(name));
            if (next >= _formula.Length || _formula[next] != '(') return known && array;

            _position = next;
            if (name.Equals("LET", StringComparison.OrdinalIgnoreCase)) {
                array = ReadBindings(depth, lambda: false);
                return _position < _formula.Length && _formula[_position] == '(' ? CallLambda(array, ReadArguments(depth)) : array;
            }
            if (name.Equals("LAMBDA", StringComparison.OrdinalIgnoreCase)) {
                array = ReadBindings(depth, lambda: true);
                while (_position < _formula.Length && char.IsWhiteSpace(_formula[_position])) _position++;
                return _position < _formula.Length && _formula[_position] == '(' ? CallLambda(array, ReadArguments(depth)) : array;
            }
            int start = _position;
            List<bool> arguments = ReadArguments(depth);
            if (_unreadable) return false;
            if (known) return CallLambda(array, arguments);
            // Only a LAMBDA saved as a name is called with a sheet in front. A space makes it an intersection with the parentheses.
            if (qualified) return onSheet && start == end && CallLambda(returnsArray: false, arguments);
            return IsNamedLambda(name, _definedName) ? CallLambda(returnsArray: false, arguments) : Call(name, arguments, start);
        }

        // Excel takes what a LAMBDA returns for a possible array, and stores one that works with an array as an array
        // formula wherever the call stands.
        private bool CallLambda(bool returnsArray, List<bool> arguments) {
            _meetsSingleValue |= returnsArray || arguments.Contains(true);
            return true;
        }

        // An add-in function has its file in front, as in Tools.xlam!Rate(1) or [1]!Rate(1).
        private static bool FollowsSheetName(string formula, int start) {
            int end = start - 1;
            if (end <= 0 || formula[end] != '!') return false;
            int first = end - 1;
            if (formula[first] == '\'') {
                for (first--; first >= 0 && (formula[first] != '\'' || first > 0 && formula[first - 1] == '\''); first--) {
                    if (formula[first] == '\'') first--;
                }
            } else {
                while (first > 0 && (IsNamePart(formula[first - 1]) || formula[first - 1] > '\x7f')) first--;
                if (first > 0 && formula[first - 1] == ']') return false;
            }
            if (first < 0) return false;
            string sheet = formula.Substring(first, end - first);
            if (sheet.IndexOf(']') >= 0) return false;
            string extension = sheet.Substring(Math.Max(sheet.LastIndexOf('.'), 0)).TrimEnd('\'').ToUpperInvariant();
            return extension is not (".XLA" or ".XLAM" or ".XLL" or ".XLS" or ".XLSB" or ".XLSM" or ".XLSX" or ".XLT" or ".XLTM");
        }

        // Built-in functions win over a name spelled like them.
        private static bool IsNamedLambda(string name, Func<string, string?>? definedName) =>
            definedName != null && name.Length != 0 && IsNameStart(name[0]) && !name.StartsWith("_xl", StringComparison.OrdinalIgnoreCase)
            && !ExcelFormulaCapabilities.IsBuiltInFunction(name) && ExcelSheet.IsLambdaText(definedName(name));

        private bool Call(string name, List<bool> arguments, int start) {
            if (name.Equals("SINGLE", StringComparison.OrdinalIgnoreCase)) return false;
            bool choice = name.Equals("IF", StringComparison.OrdinalIgnoreCase) || name.Equals("CHOOSE", StringComparison.OrdinalIgnoreCase);
            bool array = false;
            for (int index = 0; index < arguments.Count; index++) {
                if (!arguments[index]) continue;
                array = true;
                if (!(choice ? index > 0 : TakesArray(name, index))) _meetsSingleValue = true;
            }

            if (SpillingFunctions.Contains(name)) return true;
            if (!array) return false;
            return choice || ArrayResults.Contains(name)
                || name.Equals("INDEX", StringComparison.OrdinalIgnoreCase) && !SelectsOneValue(start, arguments.Count - 1);
        }

        private static bool TakesArray(string name, int index) {
            if (ArrayArguments.Contains(name)) return true;
            if (index == 0 && FirstArrayArgument.Contains(name)) return true;
            // The native operand table holds upper case names.
            name = name.ToUpperInvariant();
            switch (name) {
                // They take a reference, but calculate every value of an array.
                case "N": case "T": return false;
                case "TEXTSPLIT": case "XLOOKUP": case "FORECAST.LINEAR": case "XNPV":
                case "FORECAST.ETS": case "FORECAST.ETS.CONFINT": return index is 1 or 2;
                case "XMATCH": case "FVSCHEDULE": case "RANK.EQ": case "RANK.AVG": return index == 1;
                case "T.TEST": case "XIRR": case "FORECAST.ETS.SEASONALITY": case "FORECAST.ETS.STAT": return index < 2;
                case "AGGREGATE": return index >= 2;
                case "WORKDAY": case "NETWORKDAYS": return index == 2;
                case "WORKDAY.INTL": case "NETWORKDAYS.INTL": case "SERIESSUM": return index == 3;
                default: return ExcelNativeFormulaOperandTypes.TakesRange(name, index);
            }
        }

        // INDEX with a missing, zero or calculated position may select a whole row or column.
        private bool SelectsOneValue(int start, int positionCount) {
            string arguments = _formula.Substring(start + 1, _position - start - 2);
            int cursor = arguments.Length;
            int positions = 0;
            while (cursor > 0) {
                int end = cursor;
                while (cursor > 0 && (char.IsDigit(arguments[cursor - 1]) || arguments[cursor - 1] == '.' || char.IsWhiteSpace(arguments[cursor - 1]))) cursor--;
                if (cursor == 0 || arguments[cursor - 1] != ',') break;
                // Excel drops the fraction of a position.
                if (arguments.Substring(cursor, end - cursor).Split('.')[0].Trim().TrimStart('0').Length == 0) return false;
                positions++;
                cursor--;
            }
            return positions > 0 && positions == positionCount;
        }

        /// <summary>Reads LET names with their values or LAMBDA parameters, which hide outer names, and then the calculation.</summary>
        private bool ReadBindings(int depth, bool lambda) {
            var hidden = new List<(string Name, bool Known, bool Array)>();
            bool array;
            while (true) {
                _position++;
                while (_position < _formula.Length && char.IsWhiteSpace(_formula[_position])) _position++;
                int start = _position;
                // An optional LAMBDA parameter stands in brackets.
                bool optional = lambda && _position < _formula.Length && _formula[_position] == '[';
                if (optional) _position++;
                string name = _position < _formula.Length && IsNameStart(_formula[_position]) ? ReadPlainName() : string.Empty;
                if (optional && _position < _formula.Length && _formula[_position] == ']') _position++;
                while (_position < _formula.Length && char.IsWhiteSpace(_formula[_position])) _position++;
                bool binding = name.Length != 0 && _position < _formula.Length && _formula[_position] == ',';
                if (binding) {
                    if (!lambda) _position++;
                    array = !lambda && ReadExpression(depth + 1);
                    bool known = _names.TryGetValue(name, out bool previous);
                    hidden.Add((name, known, previous));
                    _names[name] = array;
                } else {
                    _position = start;
                    array = ReadExpression(depth + 1);
                }
                if (!binding || _unreadable || _position >= _formula.Length || _formula[_position] != ',') break;
            }

            if (_position >= _formula.Length || _formula[_position++] != ')') _unreadable = true;
            for (int index = hidden.Count - 1; index >= 0; index--) {
                if (hidden[index].Known) _names[hidden[index].Name] = hidden[index].Array;
                else _names.Remove(hidden[index].Name);
            }
            return array;
        }

        // The name without the prefixes Excel stores before newer functions and LET and LAMBDA names.
        private string ReadPlainName() {
            int start = _position;
            while (_position < _formula.Length && IsNamePart(_formula[_position])) _position++;
            string name = _formula.Substring(start, _position - start);
            foreach (string prefix in new[] { "_xlfn.", "_xlws.", "_xlpm.", "_xlop." }) {
                if (name.StartsWith(prefix, StringComparison.OrdinalIgnoreCase)) name = name.Substring(prefix.Length);
            }
            return name;
        }

        // The E of 1E-3 is not a name and its sign not an operator.
        private void SkipNumber() {
            while (_position < _formula.Length && (char.IsDigit(_formula[_position]) || _formula[_position] == '.')) _position++;
            if (_position >= _formula.Length || _formula[_position] is not ('E' or 'e')) return;
            int exponent = _position + 1;
            if (exponent < _formula.Length && _formula[exponent] is '+' or '-') exponent++;
            if (exponent < _formula.Length && char.IsDigit(_formula[exponent])) _position = exponent;
        }

        // The letters of #N/A and #DIV/0! are not names and their slash not an operator.
        private void SkipError() {
            int start = ++_position;
            while (_position < _formula.Length && (char.IsLetter(_formula[_position]) || _formula[_position] == '_')) _position++;
            string name = _formula.Substring(start, _position - start);
            string rest = name.Equals("N", StringComparison.OrdinalIgnoreCase) ? "/A"
                : name.Equals("DIV", StringComparison.OrdinalIgnoreCase) ? "/0" : string.Empty;
            if (string.Compare(_formula, _position, rest, 0, rest.Length, StringComparison.OrdinalIgnoreCase) == 0) _position += rest.Length;
            if (_position < _formula.Length && _formula[_position] is '!' or '?') _position++;
        }

        // A doubled quotation mark or apostrophe ends one quoted part and starts the next, which reads the same here.
        private void SkipQuoted(char quote) {
            int end = _formula.IndexOf(quote, _position + 1);
            if (end < 0) _unreadable = true;
            _position = end < 0 ? _formula.Length : end + 1;
        }

        // Inside brackets an apostrophe takes the next character as it is.
        private void SkipBrackets() {
            int open = 0;
            for (; _position < _formula.Length; _position++) {
                char current = _formula[_position];
                if (current == '\'') _position++;
                else if (current == '[') open++;
                else if (current == ']' && --open == 0) { _position++; return; }
            }
            _unreadable = true;
        }

        private void SkipConstant() {
            while (_position < _formula.Length && _formula[_position] != '}') {
                if (_formula[_position] == '"') SkipQuoted('"');
                else _position++;
                if (_unreadable) return;
            }
            if (_position++ >= _formula.Length) _unreadable = true;
        }

        private static bool IsNameStart(char value) => value == '_' || value == '\\' || char.IsLetter(value);
        private static bool IsNamePart(char value) => IsNameStart(value) || char.IsDigit(value) || value == '.' || value == '?';
    }
}
