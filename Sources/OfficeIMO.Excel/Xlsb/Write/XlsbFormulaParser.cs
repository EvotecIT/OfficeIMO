using OfficeIMO.Core.Internal;
using OfficeIMO.Excel.LegacyXls.Biff;
using OfficeIMO.Excel.LegacyXls.Write;
using OfficeIMO.Excel.Xlsb.Biff12;
using System.Globalization;

namespace OfficeIMO.Excel.Xlsb.Write {
    /// <summary>
    /// Parses one A1 formula into BIFF12 tokens (MS-XLSB 2.5.98). It covers the whole worksheet grid and every built-in
    /// function number of the format, and leaves the operand classes to <see cref="ExcelNativeFormulaOperandTypes"/>.
    /// </summary>
    internal sealed class XlsbFormulaParser {
        private const byte Intersection = 0x0F, Union = 0x10, Range = 0x11, Parenthesis = 0x15, MissingArgument = 0x16, ReferenceError = 0x17;
        private const string FutureFunctionPrefix = "_xlfn.";
        private const ushort IfErrorFunction = 0x01E0, UserDefinedFunction = 0x00FF;

        /// <summary>Returns the length of the pivot field or item named at a position, or 0, and its number among the names of the formula.</summary>
        internal delegate int PivotNameReader(string text, int position, out uint index);

        private readonly string _text;
        private readonly LegacyXlsFormulaNameIndex _names;
        private readonly int _sheetIndex;
        private readonly Func<ushort, ushort>? _mapExternal;
        private readonly Func<string, bool, uint?>? _declare;
        private readonly XlsbTableReferenceIndex? _tables;
        private readonly XlsbExternalReferences? _otherWorkbooks;
        private readonly bool _allowsUndefinedNames;
        private readonly PivotNameReader? _pivotNames;
        private readonly List<byte> _tokens = new();
        private readonly List<byte> _extra = new();
        // Joined references that aren't all cells of one sheet, such as A1:INDEX(B:B,5) or (Data!A1,Sales), with the depth of the
        // call they are an argument of.
        private readonly List<(int Start, int End, int Depth)> _computedReferences = new();
        // Where the formula refers to a name of LET or LAMBDA.
        private readonly Dictionary<int, string> _lambdaNames = new();
        private int _position;
        private int _callDepth;
        private bool _joinsUnions; // a comma joins references here instead of separating arguments
        private int _computed; // calls, names and references to a stated sheet so far
        private string? _reason;

        internal XlsbFormulaParser(string text, LegacyXlsFormulaNameIndex names, int sheetIndex, Func<ushort, ushort>? mapExternal,
            Func<string, bool, uint?>? declare, XlsbTableReferenceIndex? tables, XlsbExternalReferences? otherWorkbooks = null, bool allowsUndefinedNames = false,
            PivotNameReader? pivotNames = null) {
            _text = text;
            _names = names;
            _sheetIndex = sheetIndex;
            _mapExternal = mapExternal;
            _declare = declare;
            _tables = tables;
            _otherWorkbooks = otherWorkbooks;
            _allowsUndefinedNames = allowsUndefinedNames;
            _pivotNames = pivotNames;
        }

        /// <summary>The names in the formula, which it can call, by their index.</summary>
        internal Dictionary<uint, string> CalledNames { get; } = new();

        internal bool TryParse(out byte[] tokens, out byte[] extra, out string? reason) {
            tokens = Array.Empty<byte>();
            extra = Array.Empty<byte>();
            SkipWhitespace();
            if (Current == '=') _position++;
            SkipWhitespace();
            if (_position == _text.Length) {
                reason = "Formula text is empty.";
                return false;
            }
            bool parsed = TryParseGroup();
            if (parsed && _position < _text.Length) parsed = Unsupported();
            reason = parsed ? null : _reason;
            if (!parsed) return false;
            InsertComputedReferences();
            tokens = _tokens.ToArray();
            extra = _extra.ToArray();
            return true;
        }

        private char Current => _position < _text.Length ? _text[_position] : '\0';

        private void SkipWhitespace() {
            while (_position < _text.Length && char.IsWhiteSpace(_text[_position])) _position++;
        }

        private bool Fail(string reason) {
            _reason ??= reason;
            return false;
        }

        private bool Unsupported() {
            const int shown = 40;
            string rest = _text.Substring(Math.Min(_position, _text.Length));
            return Fail(rest.Length == 0 ? "The formula is incomplete."
                : $"The formula uses syntax that native XLSB formulas can't store, at '{(rest.Length > shown ? rest.Substring(0, shown) + "…" : rest)}'.");
        }

        /// <summary>Parses an expression outside a function argument, where a comma joins references into a union.</summary>
        private bool TryParseGroup() {
            bool outer = _joinsUnions;
            _joinsUnions = true;
            bool parsed = TryParseBinary(0);
            _joinsUnions = outer;
            return parsed;
        }

        // Levels from the loosest operators to the tightest. All of them are left-associative.
        private bool TryParseBinary(int level) {
            if (level == 5) return TryParseUnary();
            if (!TryParseBinary(level + 1)) return false;
            while (TryReadOperator(level, out byte token)) {
                if (!TryParseBinary(level + 1)) return false;
                _tokens.Add(token);
            }
            return true;
        }

        private bool TryReadOperator(int level, out byte token) {
            char next = _position + 1 < _text.Length ? _text[_position + 1] : '\0';
            token = (level, Current) switch {
                (0, '<') => next == '>' ? (byte)0x0E : next == '=' ? (byte)0x0A : (byte)0x09,
                (0, '>') => next == '=' ? (byte)0x0C : (byte)0x0D,
                (0, '=') => 0x0B,
                (1, '&') => 0x08,
                (2, '+') => 0x03,
                (2, '-') => 0x04,
                (3, '*') => 0x05,
                (3, '/') => 0x06,
                (4, '^') => 0x07,
                _ => 0
            };
            if (token == 0) return false;
            _position += token is 0x0E or 0x0A or 0x0C ? 2 : 1;
            return true;
        }

        private bool TryParseUnary() {
            SkipWhitespace();
            var signs = new Stack<byte>();
            while (Current is '+' or '-') {
                signs.Push(Current == '-' ? (byte)0x13 : (byte)0x12);
                _position++;
                SkipWhitespace();
            }
            if (!TryParseReferenceExpression()) return false;
            while (Current == '%') {
                _tokens.Add(0x14);
                _position++;
                SkipWhitespace();
            }
            while (signs.Count != 0) _tokens.Add(signs.Pop());
            return true;
        }

        /// <summary>Parses an operand, or references joined by ranges, intersections and unions, and the white space behind it.</summary>
        private bool TryParseReferenceExpression() {
            int start = _tokens.Count, computedBefore = _computed;
            if (!TryParseIntersection()) return false;
            // A union binds tighter than any arithmetic operator: (A1,B1+1) adds to the union.
            bool union = false;
            while (_joinsUnions && _pivotNames == null && Current == ',') {
                _position++;
                SkipWhitespace();
                if (!TryParseIntersection()) return false;
                _tokens.Add(Union);
                union = true;
            }
            if (union) MarkComputedReference(start, computedBefore);
            return true;
        }

        private bool TryParseIntersection() {
            int start = _tokens.Count, computedBefore = _computed;
            if (!TryParseRange()) return false;
            bool computed = _tokens.Count > start && _tokens[_tokens.Count - 1] == Range;
            while (true) {
                int end = _position;
                SkipWhitespace();
                // White space between two references is the intersection operator.
                if (_position == end || !StartsReference()) break;
                if (!TryParseRange()) return false;
                _tokens.Add(Intersection);
                computed = true;
            }
            if (computed) MarkComputedReference(start, computedBefore);
            return true;
        }

        private bool TryParseRange() {
            if (!TryParseOperand()) return false;
            while (true) {
                int end = _position;
                SkipWhitespace();
                if (Current != ':' || _pivotNames != null) {
                    _position = end;
                    return true;
                }
                _position++;
                SkipWhitespace();
                if (!TryParseOperand()) return false;
                _tokens.Add(Range);
            }
        }

        private bool StartsReference() {
            char current = Current;
            return _pivotNames == null && (char.IsLetter(current) || current is '_' or '\\' or '\'' or '$' or '(' or '['
                || char.IsDigit(current) && ExcelFormulaReferenceRewriter.TryReadReferenceAt(_text, _position, out _));
        }

        private bool TryParseOperand() {
            switch (Current) {
                case '\0':
                    return Unsupported();
                case '(':
                    _position++;
                    if (!TryParseGroup()) return false;
                    if (Current != ')') return Unsupported();
                    _position++;
                    _tokens.Add(Parenthesis);
                    return true;
                case '"':
                    if (!TryReadString(out string value)) return false;
                    _tokens.Add(0x17);
                    AddString(_tokens, value);
                    return true;
                case '{' when _pivotNames == null:
                    return TryParseArrayConstant();
                case '#':
                    return TryParseError();
            }
            if (ExcelFormulaSyntaxTree.TryReadFunctionName(_text, _position, out int length) && !IsIntersectedReference(length)) return TryParseCall(length);
            if (_pivotNames != null) return TryParsePivotOperand();
            if (TryReadDeletedReference(out length)) return TryAddDeletedReference(length);
            if (ExcelFormulaReferenceRewriter.TryReadReferenceAt(_text, _position, out ExcelFormulaReferenceCandidate? candidate))
                return TryAddReference(candidate!);
            if (char.IsDigit(Current) || Current == '.') return TryParseNumber();
            if (TryReadOtherWorkbookName(out string qualifier, out string name, out length)) return TryAddOtherWorkbookName(qualifier, name, length);
            if (TryReadQualifiedCall(out length)) return TryParseCall(length);
            if (ExcelFormulaSyntaxTree.TryReadQualifiedName(_text, _position, out length)) {
                string qualified = _text.Substring(_position, length);
                _position += length;
                return TryAddQualifiedName(qualified);
            }
            if (ExcelFormulaSyntaxTree.TryReadStructuredReference(_text, _position, out length, out string? table, out string selector))
                return TryAddStructuredReference(length, table, selector);
            return TryAddName();
        }

        /// <summary>Parses a field, an item or a constant. The formulas of a pivot table can't refer to cells or names of the workbook.</summary>
        private bool TryParsePivotOperand() {
            int length = _pivotNames!(_text, _position, out uint index);
            if (length == 0) return char.IsDigit(Current) || Current == '.' ? TryParseNumber() : TryAddName();
            _position += length;
            _tokens.AddRange(new byte[] { 0x18, 0x1D }); // PtgSxName
            AddUInt32(_tokens, index);
            return true;
        }

        /// <summary>Whether a name in front of a spaced parenthesis is a cell or a defined name, as in A1 (A1:B2), and not a function, as in LOG10 (5).</summary>
        private bool IsIntersectedReference(int length) {
            if (_text[_position + length] == '(') return false;
            string name = _text.Substring(_position, length);
            // A workbook that calls a newer function declares a hidden name for it, such as _xlfn.CONCAT.
            if (ExcelFormulaCapabilities.IsBuiltInFunction(name) || name.StartsWith(FutureFunctionPrefix, StringComparison.OrdinalIgnoreCase)) return false;
            return ExcelA1.TryParseCellReferenceFast(name, out int row, out int column) && row is > 0 and <= ExcelA1.MaxRows && column is > 0 and <= ExcelA1.MaxColumns
                || _names.TryGetNameIndex(name, _sheetIndex, out _) || _tables != null && _tables.TryGet(name, out _);
        }

        private bool TryReadString(out string value) {
            var builder = new StringBuilder();
            for (int index = _position + 1; index < _text.Length; index++) {
                if (_text[index] == '"') {
                    if (index + 1 == _text.Length || _text[index + 1] != '"') {
                        _position = index + 1;
                        value = builder.ToString();
                        return value.Length <= 255 || Fail("Formula text constants can hold up to 255 characters.");
                    }
                    index++;
                }
                builder.Append(_text[index]);
            }
            value = string.Empty;
            return Unsupported();
        }

        private bool TryReadNumber(out double number) {
            int end = _position;
            while (end < _text.Length && char.IsDigit(_text[end])) end++;
            if (end < _text.Length && _text[end] == '.') end++;
            while (end < _text.Length && char.IsDigit(_text[end])) end++;
            if (end < _text.Length && _text[end] is 'E' or 'e') {
                int exponent = end + 1;
                if (exponent < _text.Length && _text[exponent] is '+' or '-') exponent++;
                if (exponent < _text.Length && char.IsDigit(_text[exponent])) {
                    end = exponent;
                    while (end < _text.Length && char.IsDigit(_text[end])) end++;
                }
            }
            if (end == _position || !OfficeRoundTripText.TryParseFinite(_text.Substring(_position, end - _position), NumberStyles.Float, CultureInfo.InvariantCulture, out number)) {
                number = 0D;
                return Unsupported();
            }
            _position = end;
            return true;
        }

        private bool TryParseNumber() {
            if (!TryReadNumber(out double number)) return false;
            if (number <= ushort.MaxValue && number == Math.Floor(number)) {
                _tokens.Add(0x1E); // PtgInt
                AddUInt16(_tokens, (ushort)number);
            } else {
                _tokens.Add(0x1F); // PtgNum
                _tokens.AddRange(BitConverter.GetBytes(number));
            }
            return true;
        }

        private bool TryParseError() {
            if (!TryReadError(out byte code)) return false;
            if (code == ReferenceError && _pivotNames == null) {
                AddDeletedCell(null);
                return true;
            }
            _tokens.Add(0x1C);
            _tokens.Add(code);
            return true;
        }

        private bool TryReadError(out byte code) {
            code = 0;
            if (!ExcelFormulaSyntaxTree.TryReadErrorLiteral(_text, _position, out int length)) return Unsupported();
            string literal = _text.Substring(_position, length);
            // #REF!A1 is what remains of a reference to a deleted sheet.
            if (literal.StartsWith("#REF!", StringComparison.OrdinalIgnoreCase)) literal = "#REF!";
            if (!ExcelErrorCode.TryGetCode(literal, out code)) return Unsupported();
            _position += length;
            return true;
        }

        /// <summary>Adds PtgRefErr or PtgRefErr3d, which Excel stores for #REF! so that it can stand wherever a reference can.</summary>
        private void AddDeletedCell(ushort? sheet) {
            AddReferenceToken(0x2A, sheet);
            _tokens.AddRange(new byte[6]);
        }

        private bool TryAddDeletedReference(int length) {
            string qualifier = ExcelReference.NormalizeQualifierForComparison(_text.Substring(_position, length - "!#REF!".Length));
            ushort sheet = 0;
            // Without the sheet or the link, all that is left is the error.
            bool known = IsOtherWorkbook(qualifier) ? _otherWorkbooks?.TryGetSheets(qualifier, out sheet, out _, out _) == true : TryGetSheet(qualifier, out sheet, out _);
            _position += length;
            AddDeletedCell(known ? sheet : null);
            return true;
        }

        /// <summary>Reads Sheet1!#REF!, a reference whose cells were deleted.</summary>
        private bool TryReadDeletedReference(out int length) {
            const string deleted = "!#REF!";
            int index = _position;
            if (_text[index] == '\'') {
                for (index++; index < _text.Length; index++) {
                    if (_text[index] != '\'') continue;
                    if (index + 1 == _text.Length || _text[index + 1] != '\'') break;
                    index++;
                }
                index++;
            } else {
                while (index < _text.Length && (char.IsLetterOrDigit(_text[index]) || _text[index] is '_' or '.' or ':' or '[' or ']')) index++;
            }
            length = index + deleted.Length - _position;
            return index > _position && index < _text.Length && string.CompareOrdinal(_text, index, deleted, 0, deleted.Length) == 0;
        }

        /// <summary>Parses {1,2;3,4} into a PtgArray whose values follow the formula as a PtgExtraArray (2.5.98.41).</summary>
        private bool TryParseArrayConstant() {
            var values = new List<byte>();
            int rows = 1, columns = 0, column = 0;
            _position++;
            while (true) {
                SkipWhitespace();
                if (Current is ',' or ';' or '}') return Fail("Native XLSB formulas cannot store empty array-constant elements.");
                if (!TryReadArrayValue(values)) return false;
                column++;
                SkipWhitespace();
                char separator = Current;
                if (separator is not (',' or ';' or '}')) return Unsupported();
                _position++;
                if (separator == ',') continue;
                if (rows == 1) columns = column;
                else if (column != columns) return Fail("The rows of the formula's array constant differ in length.");
                if (separator == '}') break;
                rows++;
                column = 0;
            }
            _tokens.Add(0x60);
            _tokens.AddRange(new byte[14]);
            AddUInt32(_extra, (uint)rows);
            AddUInt32(_extra, (uint)columns);
            _extra.AddRange(values);
            return true;
        }

        private bool TryReadArrayValue(List<byte> values) {
            if (Current == '"') {
                if (!TryReadString(out string text)) return false;
                values.Add(0x01); // SerStr
                AddUInt16(values, (ushort)text.Length);
                values.AddRange(Encoding.Unicode.GetBytes(text));
                return true;
            }
            if (Current == '#') {
                if (!TryReadError(out byte code)) return false;
                values.AddRange(new byte[] { 0x04, code, 0, 0, 0 }); // SerErr
                return true;
            }
            foreach (string literal in new[] { "TRUE", "FALSE" }) {
                if (string.Compare(_text, _position, literal, 0, literal.Length, StringComparison.OrdinalIgnoreCase) != 0) continue;
                _position += literal.Length;
                values.AddRange(new byte[] { 0x02, literal.Length == 4 ? (byte)1 : (byte)0 }); // SerBool
                return true;
            }
            bool negative = Current == '-';
            if (Current is '+' or '-') _position++;
            SkipWhitespace();
            if (!TryReadNumber(out double number)) return false;
            values.Add(0x00); // SerNum
            values.AddRange(BitConverter.GetBytes(negative && number != 0D ? -number : number));
            return true;
        }

        private bool TryParseCall(int nameLength) {
            string name = _text.Substring(_position, nameLength);
            _position += nameLength;
            SkipWhitespace();
            _position++; // the opening parenthesis
            bool stored = XlsbFunctions.TryGetFunction(name, out ushort functionId, out bool isFixed);
            string canonical = string.Empty;
            if (!stored) {
                functionId = UserDefinedFunction;
                if (!TryAddCalledName(name, out canonical)) return false;
            }
            var arguments = new List<int>();
            if (!TryParseArguments(arguments)) return false;
            int count = arguments.Count;
            if (!stored) {
                if (!DeclaresNames(canonical, arguments)) return Fail($"The names in the {name} call can't be stored in a native XLSB formula.");
                if (++count > byte.MaxValue) return Fail($"Function '{name}' has more than 254 arguments.");
            } else if (!XlsbFunctions.IsSupportedArgumentCount(functionId, count)) {
                return Fail($"Formula function {name.ToUpperInvariant()} does not accept {count} arguments.");
            }
            // The formulas of a pivot table can't hold the functions of a list in cells, nor mark a volatile function (2.5.98.15).
            if (_pivotNames != null && functionId is (>= 0x28 and <= 0x2D) or 0x2F or 0xBD or 0xC3 or 0xC4 or 0xC7 or 0x166)
                return Fail($"Function '{name}' can't be used in the formula of a pivot table.");
            if (_pivotNames == null && LegacyXlsFormulaFunctionWriterMetadata.IsVolatileFixedFunction(functionId)) _tokens.AddRange(new byte[] { 0x19, 0x01, 0, 0 });
            if (stored && isFixed && functionId != IfErrorFunction) {
                _tokens.Add(0x41); // PtgFunc
            } else {
                _tokens.Add(0x42); // PtgFuncVar
                _tokens.Add((byte)count);
            }
            AddUInt16(_tokens, functionId);
            // A name without a canonical spelling is a parameter, a defined name or an unknown function. Like LET, it can give a lambda.
            return stored || TryParseLambdaCalls(canonical.Length == 0 || canonical is "_xlfn.LAMBDA" or "_xlfn.LET", called: canonical != "_xlfn.LAMBDA");
        }

        /// <summary>
        /// Parses the arguments of a lambda that is called where it is written, as in LAMBDA(x,x+1)(5). The call takes the lambda
        /// itself as its first parameter, where other calls have the name of the function. When the result is a lambda, its call
        /// follows in the same way, as in LAMBDA(x,LAMBDA(y,x+y))(1)(2) or, for a name or a LET, Adder(1)(2).
        /// </summary>
        private bool TryParseLambdaCalls(bool isLambda, bool called) {
            for (; ; called = true) {
                int end = _position;
                SkipWhitespace();
                if (Current != '(') {
                    _position = end;
                    return true;
                }
                if ((!isLambda || called) && _position != end) {
                    // After a space, it is an intersection, as in XLOOKUP(1,A1:A9,B1:B9) (B1:B9).
                    _position = end;
                    return true;
                }
                if (!isLambda) return Unsupported();
                _position++;
                var arguments = new List<int>();
                if (!TryParseArguments(arguments)) return false;
                if (arguments.Count + 1 > byte.MaxValue) return Fail("A lambda is called with more than 254 arguments.");
                _tokens.Add(0x42); // PtgFuncVar
                _tokens.Add((byte)(arguments.Count + 1));
                AddUInt16(_tokens, UserDefinedFunction);
            }
        }

        /// <summary>
        /// Adds the PtgName that a call by name starts with: a future function, a parameter, a defined name that holds a lambda
        /// or a function the workbook doesn't define.
        /// </summary>
        private bool TryAddCalledName(string name, out string canonical) {
            // user-defined-or-future-function (2.5.98.10, iftab 0x00FF): PtgName to the BrtName, then the arguments,
            // then PtgFuncVar counting the name as its first parameter.
            canonical = string.Empty;
            if (name.IndexOf('!') >= 0) return TryAddQualifiedName(name);
            string storedName = XlsbFunctions.ToStoredName(name);
            if (!storedName.StartsWith(FutureFunctionPrefix, StringComparison.OrdinalIgnoreCase)) {
                if (name.StartsWith(XlsbFutureFunctions.ParameterPrefix, StringComparison.OrdinalIgnoreCase)) return TryAddLambdaName(name);
                if (_names.TryGetNameIndex(name, _sheetIndex, out uint defined)) return TryAddName(defined, name);
                bool declares = XlsbFutureFunctions.IsUndefinedFunctionName(name) && !(_tables != null && _tables.TryGet(name, out _));
                return declares && _declare?.Invoke(name, false) is uint added
                    ? TryAddName(added, name)
                    : Fail($"Function '{name}' is not supported by native XLSB formula generation.");
            }
            if (!XlsbFutureFunctions.TryGetName(storedName, out canonical) || !XlsbFutureFunctions.IsEncodable(canonical))
                return Fail($"Future function '{name}' is not supported by native XLSB formula generation.");
            uint? nameIndex = _declare?.Invoke(canonical, false);
            return nameIndex.HasValue
                ? TryAddName(nameIndex.Value, canonical)
                : Fail($"Native XLSB writing cannot add the defined name that future function '{canonical}' requires here.");
        }

        private bool TryAddLambdaName(string name) {
            if (!XlsbFutureFunctions.IsLambdaName(name)) return Fail($"'{name}' is not a name that LET and LAMBDA can use.");
            bool declared = _names.TryGetNameIndex(name, -1, out uint known);
            if (_names.TryGetNameIndex(name, _sheetIndex, out uint visible) && (!declared || visible != known))
                return Fail($"The worksheet has its own name '{name}', which hides the one that the formula declares.");
            uint? nameIndex = declared ? known : _declare?.Invoke(name, false);
            if (!nameIndex.HasValue) return Fail($"Native XLSB writing cannot add the name '{name}' here.");
            _lambdaNames[_tokens.Count] = name;
            return TryAddName(nameIndex.Value, name);
        }

        /// <summary>Whether LET and LAMBDA have a plain name wherever they declare one (let-params and lambda-params, 2.5.98.10).</summary>
        private bool DeclaresNames(string function, List<int> arguments) {
            bool let = function == "_xlfn.LET";
            if (!let && function != "_xlfn.LAMBDA") return true;
            if (arguments.Count == 0 || let && (arguments.Count < 3 || arguments.Count % 2 == 0)) return false;
            for (int index = 0; index < arguments.Count - 1; index += let ? 2 : 1) {
                if (arguments[index + 1] - arguments[index] != 5 || !_lambdaNames.TryGetValue(arguments[index], out string? name)
                    || !name.StartsWith(XlsbFutureFunctions.ParameterPrefix, StringComparison.OrdinalIgnoreCase)
                        && (let || !name.StartsWith(XlsbFutureFunctions.OptionalParameterPrefix, StringComparison.OrdinalIgnoreCase))) return false;
            }
            return true;
        }

        /// <summary>Parses the arguments of a call and collects where the tokens of each one start.</summary>
        private bool TryParseArguments(List<int> starts) {
            bool joinsUnions = _joinsUnions;
            _joinsUnions = false;
            _callDepth++;
            bool parsed = TryParseArgumentList(starts);
            _callDepth--;
            _joinsUnions = joinsUnions;
            _computed++;
            return parsed;
        }

        private bool TryParseArgumentList(List<int> starts) {
            SkipWhitespace();
            if (Current == ')') {
                _position++;
                return true;
            }
            while (true) {
                SkipWhitespace();
                starts.Add(_tokens.Count);
                if (Current is ',' or ')') _tokens.Add(MissingArgument);
                else if (!TryParseBinary(0)) return false;
                char separator = Current;
                if (separator is not (',' or ')')) return Unsupported();
                _position++;
                if (separator == ')') return true;
            }
        }

        private bool TryAddReference(ExcelFormulaReferenceCandidate candidate) {
            if (candidate.HasSpill) return Unsupported();
            ExcelReference reference = candidate.Reference;
            ushort? sheet = null;
            if (reference.IsQualified) {
                ushort index;
                bool spansSheets;
                if (IsOtherWorkbook(reference.Qualifier!)) {
                    if (_otherWorkbooks == null) return Fail("Native XLSB writing cannot refer to another workbook here.");
                    if (!_otherWorkbooks.TryGetSheets(reference.Qualifier!, out index, out spansSheets, out string? problem)) return Fail(problem!);
                } else if (!TryGetSheet(reference.Qualifier!, out index, out spansSheets)) return Fail($"The formula refers to '{reference.Qualifier}', which is not a worksheet of this workbook.");
                sheet = index;
                // Excel gives #VALUE! for two cells over several sheets that a range operator joins, unlike for an area over them.
                if (spansSheets && reference.Kind == ExcelReferenceKind.Range && candidate.Text.IndexOf(':', candidate.Text.IndexOf('!')) < candidate.Text.LastIndexOf('!')) {
                    AddCell(sheet, reference.Start);
                    AddCell(sheet, reference.End);
                    _tokens.Add(Range);
                    _position += candidate.Length;
                    return true;
                }
            }
            _position += candidate.Length;
            if (reference.Kind == ExcelReferenceKind.Cell) {
                AddCell(sheet, reference.Start);
                return true;
            }
            reference.GetBounds(out int firstRow, out int firstColumn, out int lastRow, out int lastColumn);
            // A coordinate keeps its own $ when the corners were written in another order.
            bool swapRows = reference.Start.Row > reference.End.Row, swapColumns = reference.Start.Column > reference.End.Column;
            ExcelReferencePoint start = reference.Start, end = reference.End;
            AddReferenceToken(0x25, sheet);
            AddUInt32(_tokens, (uint)(firstRow - 1));
            AddUInt32(_tokens, (uint)(lastRow - 1));
            AddUInt16(_tokens, ColumnBits(firstColumn, (swapRows ? end : start).RowAbsolute, (swapColumns ? end : start).ColumnAbsolute, reference.Kind));
            AddUInt16(_tokens, ColumnBits(lastColumn, (swapRows ? start : end).RowAbsolute, (swapColumns ? start : end).ColumnAbsolute, reference.Kind));
            return true;
        }

        private void AddCell(ushort? sheet, ExcelReferencePoint cell) {
            AddReferenceToken(0x24, sheet);
            AddUInt32(_tokens, (uint)(cell.Row - 1));
            AddUInt16(_tokens, ColumnBits(cell.Column, cell.RowAbsolute, cell.ColumnAbsolute, ExcelReferenceKind.Cell));
        }

        private void AddReferenceToken(byte token, ushort? sheet) {
            _tokens.Add(!sheet.HasValue ? token : (byte)(token == 0x2A ? 0x3C : token + 0x16)); // PtgRef, PtgArea and PtgRefErr, or their three-dimensional forms
            if (!sheet.HasValue) return;
            AddUInt16(_tokens, sheet.Value);
            _computed++;
        }

        // Whole columns have no row to be relative, and whole rows no column.
        private static ushort ColumnBits(int column, bool rowAbsolute, bool columnAbsolute, ExcelReferenceKind kind) =>
            (ushort)(column - 1
                | (columnAbsolute || kind == ExcelReferenceKind.WholeRow ? 0 : 0x4000)
                | (rowAbsolute || kind == ExcelReferenceKind.WholeColumn ? 0 : 0x8000));

        private bool TryGetSheet(string qualifier, out ushort index, out bool spansSheets) {
            spansSheets = false;
            if (!_names.TryGetExternSheetIndex(ExcelReference.NormalizeQualifierForComparison(qualifier), out index)) {
                spansSheets = ExcelReference.TryGetThreeDimensionalSheetRange(qualifier, out string first, out string last)
                    && _names.TryGetExternSheetRangeIndex(first, last, out index);
                if (!spansSheets) return false;
            }
            index = _mapExternal?.Invoke(index) ?? index;
            return true;
        }

        private bool TryAddStructuredReference(int length, string? tableName, string selector) {
            if (tableName == null) return Fail($"Structured reference '{selector}' needs a table name outside a table definition.");
            if (_tables == null || !_tables.TryGet(tableName, out var table)) return Fail($"Table '{tableName}' does not exist in the workbook.");
            if (!XlsbStructuredReferences.TryEncode(selector, table, _names, _mapExternal, out byte[] token, out string? problem)) return Fail(problem!);
            _tokens.AddRange(token);
            _position += length;
            return true;
        }

        private static bool IsOtherWorkbook(string qualifier) => ExcelReference.NormalizeQualifierForComparison(qualifier).StartsWith("[", StringComparison.Ordinal);

        /// <summary>Reads [1]!Name, [1]Sheet1!Name, '[1]Sheet 1'!Name or [1]!'item', a name of another workbook or an item of a DDE or OLE link.</summary>
        private bool TryReadOtherWorkbookName(out string qualifier, out string name, out int length) {
            qualifier = name = string.Empty;
            length = 0;
            if (Current is not ('[' or '\'')) return false;
            int end = _position;
            if (Current == '\'') {
                if (_position + 1 >= _text.Length || _text[_position + 1] != '[' || !TryReadQuoted(ref end)) return false;
            } else {
                end = _text.IndexOf(']', _position) + 1;
                if (end == 0) return false;
                while (end < _text.Length && (char.IsLetterOrDigit(_text[end]) || _text[end] is '_' or '.')) end++;
            }
            if (end >= _text.Length || _text[end] != '!') return false;
            qualifier = _text.Substring(_position, end - _position);
            int start = ++end;
            if (end < _text.Length && _text[end] == '\'') {
                if (!TryReadQuoted(ref end)) return false;
            } else {
                while (end < _text.Length && (ExcelFormulaSyntaxTree.IsNamePart(_text[end]) || _text[end] == '?')) end++;
            }
            name = ExcelReference.NormalizeQualifierForComparison(_text.Substring(start, end - start));
            length = end - _position;
            return name.Length != 0;
        }

        /// <summary>Reads [1]!Sales[Qty], a reference to a table of another workbook.</summary>
        private bool TryAddOtherWorkbookTable(string qualifier, string table, int length) {
            int start = _position + length;
            if (!ExcelFormulaSyntaxTree.TryReadStructuredReference(_text, start, out int selectorLength, out _, out string selector)) return Unsupported();
            if (_otherWorkbooks == null) return Fail("Native XLSB writing cannot refer to another workbook here.");
            if (!_otherWorkbooks.TryGetWorkbook(qualifier, out ushort entry, out string? problem)
                || !XlsbStructuredReferences.TryEncodeLinked(selector, table, entry, out byte[] token, out byte[] extra, out problem)) return Fail(problem!);
            _tokens.AddRange(token);
            _extra.AddRange(extra);
            _position = start + selectorLength;
            return true;
        }

        /// <summary>Reads Sheet1!Name or 'Sheet 1'!Name in front of an opening parenthesis: a call of a lambda that a worksheet's name holds.</summary>
        private bool TryReadQualifiedCall(out int length) {
            length = 0;
            int end = _position;
            if (Current == '\'') {
                if (!TryReadQuoted(ref end)) return false;
            } else {
                while (end < _text.Length && ExcelFormulaSyntaxTree.IsNamePart(_text[end])) end++;
            }
            if (end == _position || end >= _text.Length || _text[end] != '!') return false;
            int name = ++end;
            while (end < _text.Length && ExcelFormulaSyntaxTree.IsNamePart(_text[end])) end++;
            if (end == name || end >= _text.Length || _text[end] != '(') return false;
            length = end - _position;
            return true;
        }

        private bool TryReadQuoted(ref int position) {
            for (int index = position + 1; index < _text.Length; index++) {
                if (_text[index] != '\'') continue;
                if (index + 1 < _text.Length && _text[index + 1] == '\'') { index++; continue; }
                position = index + 1;
                return true;
            }
            return false;
        }

        private bool TryAddOtherWorkbookName(string qualifier, string name, int length) {
            // [0]! is this workbook, for a name that one of the sheet hides.
            if (ExcelReference.NormalizeQualifierForComparison(qualifier) == "[0]") {
                if (!TryFindName(name, -1, out uint own)) return Fail($"The formula refers to '{qualifier}!{name}', which this workbook does not define.");
                _position += length;
                return TryAddName(own, name);
            }
            if (_position + length < _text.Length && _text[_position + length] == '[') return TryAddOtherWorkbookTable(qualifier, name, length);
            if (_otherWorkbooks == null) return Fail("Native XLSB writing cannot refer to another workbook here.");
            if (!_otherWorkbooks.TryGetName(qualifier, name, out ushort entry, out uint index, out string? problem)) return Fail(problem!);
            _tokens.Add(0x39); // PtgNameX
            AddUInt16(_tokens, entry);
            AddUInt32(_tokens, index);
            _position += length;
            return true;
        }

        private bool TryAddQualifiedName(string text) {
            int separator = text.LastIndexOf('!');
            string name = text.Substring(separator + 1);
            string sheet = ExcelReference.NormalizeQualifierForComparison(text.Substring(0, separator));
            // PtgName counts the names of every worksheet, and the name's record states its own one.
            return _names.TryGetSheetNameIndex(sheet, name, out _, out uint nameIndex)
                || OtherSpelling(name) is string builtIn && _names.TryGetSheetNameIndex(sheet, builtIn, out _, out nameIndex)
                || _names.TryGetWorkbookNameIndex(sheet, name, _sheetIndex, out nameIndex)
                ? TryAddName(nameIndex, name)
                : Fail($"The formula refers to '{text}', which this workbook does not define.");
        }

        private bool TryFindName(string name, int sheet, out uint nameIndex) =>
            _names.TryGetNameIndex(name, sheet, out nameIndex) || OtherSpelling(name) is string builtIn && _names.TryGetNameIndex(builtIn, sheet, out nameIndex);

        /// <summary>A print area or print titles are _xlnm.Print_Area in the list of names of SpreadsheetML, and Print_Area in formulas and XLSB records.</summary>
        private static string? OtherSpelling(string name) {
            const string prefix = "_xlnm.";
            string plain = name.StartsWith(prefix, StringComparison.OrdinalIgnoreCase) ? name.Substring(prefix.Length) : name;
            return !plain.Equals("Print_Area", StringComparison.OrdinalIgnoreCase) && !plain.Equals("Print_Titles", StringComparison.OrdinalIgnoreCase) ? null
                : plain.Length == name.Length ? prefix + name : plain;
        }

        private bool TryAddName() {
            int end = _position;
            while (end < _text.Length && ExcelFormulaSyntaxTree.IsNamePart(_text[end]) || end < _text.Length && _text[end] == '?') end++;
            if (end == _position) return Unsupported();
            string name = _text.Substring(_position, end - _position);
            if (name.Equals("TRUE", StringComparison.OrdinalIgnoreCase) || name.Equals("FALSE", StringComparison.OrdinalIgnoreCase)) {
                _tokens.Add(0x1D);
                _tokens.Add(name.Length == 4 ? (byte)1 : (byte)0);
            } else if (name.StartsWith(XlsbFutureFunctions.ParameterPrefix, StringComparison.OrdinalIgnoreCase)
                || name.StartsWith(XlsbFutureFunctions.OptionalParameterPrefix, StringComparison.OrdinalIgnoreCase)
                || name.StartsWith(XlsbFutureFunctions.FunctionArgumentPrefix, StringComparison.OrdinalIgnoreCase)) {
                if (!TryAddLambdaName(name)) return false;
            } else if (TryFindName(name, _sheetIndex, out uint nameIndex)) {
                if (!TryAddName(nameIndex, name)) return false;
            } else if (_tables != null && _tables.TryGet(name, out var table)) {
                // A bare table name stands for the data rows of every column.
                if (!XlsbStructuredReferences.TryEncode(null, table, _names, _mapExternal, out byte[] token, out string? problem)) return Fail(problem!);
                _tokens.AddRange(token);
            } else if (_allowsUndefinedNames && XlsbFutureFunctions.IsUndefinedFunctionName(name) && _declare?.Invoke(name, true) is uint undefined) {
                // The result is #NAME? until the workbook gets such a name.
                TryAddName(undefined, name);
            } else {
                return Fail($"The formula refers to '{name}', which this workbook does not define.");
            }
            _position = end;
            return true;
        }

        private bool TryAddName(uint nameIndex, string name) {
            if (nameIndex == XlsbNewWorkbookFormulaContext.LeftOutName) return Fail($"The formula refers to '{name}', which the save leaves out.");
            CalledNames[nameIndex] = name;
            _tokens.Add(0x23);
            AddUInt32(_tokens, nameIndex);
            _computed++;
            return true;
        }

        private void MarkComputedReference(int start, int computedBefore) {
            if (_computed == computedBefore) return;
            // One header covers the whole expression, but the arguments of its calls keep their own.
            _computedReferences.RemoveAll(item => item.Start >= start && item.Depth == _callDepth);
            _computedReferences.Add((start, _tokens.Count, _callDepth));
        }

        /// <summary>Puts PtgMemFunc in front of each reference that has to be worked out every time, because a part of it is a function, a name or on a stated sheet.</summary>
        private void InsertComputedReferences() {
            // References that start together are nested: the shorter one is inside, so its header goes in first.
            foreach (var item in _computedReferences.OrderByDescending(item => item.Start).ThenBy(item => item.End)) {
                int inner = _computedReferences.Count(other => other != item && other.Start >= item.Start && other.End <= item.End);
                int length = item.End - item.Start + inner * 3;
                _tokens.InsertRange(item.Start, new byte[] { 0x29, (byte)length, (byte)(length >> 8) });
            }
        }

        private static void AddString(List<byte> target, string value) {
            AddUInt16(target, (ushort)value.Length);
            target.AddRange(Encoding.Unicode.GetBytes(value));
        }

        private static void AddUInt16(List<byte> target, ushort value) {
            target.Add((byte)value);
            target.Add((byte)(value >> 8));
        }

        private static void AddUInt32(List<byte> target, uint value) {
            AddUInt16(target, (ushort)value);
            AddUInt16(target, (ushort)(value >> 16));
        }
    }
}
