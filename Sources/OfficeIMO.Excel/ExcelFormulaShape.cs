namespace OfficeIMO.Excel {
    /// <summary>
    /// The relative shape of a formula: its text with every relative cell reference written as an offset from the cell
    /// that holds the formula, the way R1C1 notation writes it. A formula filled down a column (=B2*C2, =B3*C3, ...)
    /// has one shape, so a calculation pass parses and compiles that shape once and every cell evaluates it against its
    /// own position.
    /// </summary>
    /// <remarks>
    /// A shape keeps the formula's text everywhere except its relative cell references. Each of those becomes one
    /// token: <see cref="CellMarker"/>, then the row and the column, each written as <c>A</c> and an absolute index,
    /// <c>P</c> and a forward offset, or <c>N</c> and a backward offset. A range writes both corners that way around
    /// its colon. The marker is a private-use character no formula holds, so the evaluator's scanners read a token as
    /// one operand and only reference parsing, which resolves it against the evaluating cell, reads inside it.
    /// A formula is given a shape only when every part of it is read the same way from either text: references and
    /// sheet qualifiers, numbers, strings, error literals, array constants, operators and calls to the functions in
    /// <see cref="ShapeFunctions"/>. Names, structured and external references, whole rows and columns with relative
    /// parts, intersections and anything else keep the formula's own text.
    /// </remarks>
    internal static class ExcelFormulaShape {
        /// <summary>Starts a relative cell reference in a shape.</summary>
        internal const char CellMarker = '';

        private const byte RowRelative = 1;
        private const byte ColumnRelative = 2;

        /// <summary>
        /// Functions whose arguments the evaluator reads only as values or through reference parsing. Functions that
        /// read a reference's text, position or formula (ROW, OFFSET, INDIRECT, FORMULATEXT, ...) keep A1 text.
        /// </summary>
        private static readonly HashSet<string> ShapeFunctions = new HashSet<string>(StringComparer.OrdinalIgnoreCase) {
            "SUM", "AVERAGE", "AVERAGEA", "MIN", "MINA", "MAX", "MAXA", "COUNT", "COUNTA", "COUNTBLANK",
            "COUNTIF", "SUMIF", "AVERAGEIF", "COUNTIFS", "SUMIFS", "AVERAGEIFS", "MINIFS", "MAXIFS",
            "PRODUCT", "MEDIAN", "SUMSQ", "LARGE", "SMALL", "SUBTOTAL", "SUMPRODUCT",
            "MODE.SNGL", "MODE", "GEOMEAN", "HARMEAN", "AVEDEV", "DEVSQ", "SUMXMY2", "SUMX2MY2", "SUMX2PY2",
            "STDEV.S", "STDEV.P", "VAR.S", "VAR.P", "PERCENTILE.INC", "PERCENTILE.EXC", "QUARTILE.INC", "QUARTILE.EXC",
            "PERCENTRANK.INC", "PERCENTRANK.EXC", "RANK.EQ", "RANK.AVG", "COVAR", "COVARIANCE.P", "COVARIANCE.S",
            "CORREL", "SLOPE", "INTERCEPT", "RSQ", "FORECAST.LINEAR", "FORECAST.ETS", "FORECAST.ETS.CONFINT", "FORECAST.ETS.SEASONALITY", "FORECAST.ETS.STAT", "PROB",
            "PMT", "IPMT", "PPMT", "PV", "FV", "NPER", "NPV", "RATE", "IRR", "XIRR", "XNPV", "DOLLARDE", "DOLLARFR", "ISPMT",
            "VLOOKUP", "HLOOKUP", "XLOOKUP", "INDEX", "MATCH", "XMATCH", "LOOKUP",
            "CONCAT", "CONCATENATE", "TEXT", "TEXTJOIN", "TEXTBEFORE", "TEXTAFTER", "LEFT", "RIGHT", "MID", "LEN", "TRIM",
            "UPPER", "LOWER", "PROPER", "SUBSTITUTE", "FIND", "SEARCH", "VALUE", "EXACT", "REPT",
            "ABS", "SIGN", "ROUND", "ROUNDUP", "ROUNDDOWN", "MROUND", "TRUNC", "INT", "CEILING.MATH", "FLOOR.MATH",
            "CEILING", "FLOOR", "EVEN", "ODD", "FACT", "COMBIN", "GCD", "LCM", "POWER", "SQRT", "LN", "LOG", "LOG10", "EXP",
            "PI", "RADIANS", "DEGREES", "MOD", "RANDBETWEEN",
            "DATE", "TIME", "DATEVALUE", "TIMEVALUE", "TODAY", "NOW", "YEAR", "MONTH", "DAY", "HOUR", "MINUTE", "SECOND",
            "DATEDIF", "YEARFRAC", "EDATE", "EOMONTH", "DAYS", "DAYS360", "WEEKDAY", "WEEKNUM", "ISOWEEKNUM",
            "NETWORKDAYS", "WORKDAY", "WORKDAY.INTL",
            "IF", "IFS", "SWITCH", "CHOOSE", "ISBLANK", "ISNUMBER", "ISLOGICAL", "ISTEXT", "ISERROR", "ISERR", "ISNA",
            "TRUE", "FALSE", "NA", "AND", "OR", "NOT", "IFERROR", "IFNA",
            "NORM.DIST", "NORM.INV", "NORM.S.DIST", "NORM.S.INV", "T.DIST", "T.DIST.2T", "T.DIST.RT", "T.INV", "T.INV.2T",
            "CHISQ.DIST", "CHISQ.DIST.RT", "CHISQ.INV", "CHISQ.INV.RT", "NORMDIST", "NORMINV", "NORMSDIST", "NORMSINV",
            "TDIST", "TINV", "CHIDIST", "CHIINV", "FISHER", "FISHERINV", "PHI", "GAUSS", "STANDARDIZE",
        };

        /// <summary>Tells whether text is one of Excel's error values, which readers return as text.</summary>
        internal static bool IsErrorLiteral(string text) => text.Length > 0 && text[0] == '#' && Array.IndexOf(ErrorLiterals, text) >= 0;

        private static readonly string[] ErrorLiterals = { "#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#NUM!", "#N/A", "#NULL!" };

        /// <summary>
        /// Writes the shape of <paramref name="formula"/>, held by the cell at <paramref name="row"/> and
        /// <paramref name="column"/>, into <paramref name="buffer"/>. Returns false when the formula has no relative
        /// reference, so its own text already is its shape, or when it holds anything a shape does not read the same way.
        /// </summary>
        internal static bool TryEncode(string formula, int row, int column, ref char[] buffer, out int length) {
            length = 0;
            if (row <= 0 || column <= 0 || formula.Length == 0 || formula.Length > 8192) return false;
            var writer = new Writer(buffer, formula.Length + 32);
            bool relative = false;
            // Whether the last significant item was an operand, which a following operand would intersect.
            bool afterOperand = false;
            bool pendingSpace = false;
            int index = 0;
            while (index < formula.Length) {
                char ch = formula[index];
                if (ch == CellMarker) return false;
                if (char.IsWhiteSpace(ch)) {
                    pendingSpace = true;
                    writer.Append(ch);
                    index++;
                    continue;
                }
                bool startsOperand = ch == '"' || ch == '\'' || ch == '#' || ch == '{' || ch == '(' || ch == '$' || ch == '.' || ch == '_'
                    || char.IsLetterOrDigit(ch);
                // A space between two operands is Excel's intersection operator.
                if (pendingSpace && afterOperand && startsOperand) return false;
                pendingSpace = false;

                if (ch == '"') {
                    int end = SkipString(formula, index);
                    if (end < 0) return false;
                    writer.Append(formula, index, end - index);
                    index = end;
                    afterOperand = true;
                    continue;
                }
                if (ch == '{') {
                    int end = SkipArrayConstant(formula, index);
                    if (end < 0) return false;
                    writer.Append(formula, index, end - index);
                    index = end;
                    afterOperand = true;
                    continue;
                }
                if (ch == '#') {
                    string? error = MatchErrorLiteral(formula, index);
                    if (error == null) return false;
                    writer.Append(formula, index, error.Length);
                    index += error.Length;
                    afterOperand = true;
                    continue;
                }
                if (ch == '\'') {
                    // A quoted sheet name, which must qualify a reference.
                    int end = SkipQuoted(formula, index);
                    // A colon in a quoted qualifier separates 3D sheet endpoints.
                    // The 3D resolver reads the original A1 coordinates.
                    if (end < 0 || end >= formula.Length || formula[end] != '!'
                        || formula.IndexOf(':', index, end - index) >= 0) return false;
                    writer.Append(formula, index, end + 1 - index);
                    index = end + 1;
                    if (!TryEncodeReference(formula, ref index, row, column, ref writer, ref relative)) return false;
                    afterOperand = true;
                    continue;
                }
                if (IsWordCharacter(ch)) {
                    int end = SkipWord(formula, index);
                    int next = end;
                    while (next < formula.Length && char.IsWhiteSpace(formula[next])) next++;
                    if (next < formula.Length && formula[next] == '(') {
                        // A function call: only names whose arguments the evaluator reads as values.
                        if (!IsShapeFunction(formula, index, end)) return false;
                        writer.Append(formula, index, end - index);
                        index = end;
                        afterOperand = false;
                        continue;
                    }
                    if (end < formula.Length && formula[end] == '!') {
                        // An unquoted sheet name qualifying a reference.
                        writer.Append(formula, index, end + 1 - index);
                        index = end + 1;
                        if (!TryEncodeReference(formula, ref index, row, column, ref writer, ref relative)) return false;
                        afterOperand = true;
                        continue;
                    }
                    if (char.IsDigit(ch) || ch == '.') {
                        if (!TryCopyNumberOrRows(formula, ref index, ref writer)) return false;
                        afterOperand = true;
                        continue;
                    }
                    if (IsWord(formula, index, end, "TRUE") || IsWord(formula, index, end, "FALSE")) {
                        if (end < formula.Length && formula[end] == ':') return false;
                        writer.Append(formula, index, end - index);
                        index = end;
                        afterOperand = true;
                        continue;
                    }
                    if (!TryEncodeReference(formula, ref index, row, column, ref writer, ref relative)) return false;
                    afterOperand = true;
                    continue;
                }
                switch (ch) {
                    case '+': case '-': case '*': case '/': case '^': case '&': case '=': case '<': case '>': case ',':
                    case '(':
                        writer.Append(ch);
                        index++;
                        afterOperand = false;
                        continue;
                    case '%': case ')':
                        writer.Append(ch);
                        index++;
                        afterOperand = true;
                        continue;
                    default:
                        // Structured references, implicit intersection, spills, unions and anything else keep A1 text.
                        return false;
                }
            }
            // A shape longer than the evaluator accepts would stop a formula it calculates as written, so it keeps its A1 text.
            if (!relative || writer.Length > 8192) return false;
            buffer = writer.Buffer;
            length = writer.Length;
            return true;
        }

        /// <summary>
        /// Encodes the reference that starts at <paramref name="index"/>: a cell, a cell range, or a whole-row or
        /// whole-column range, which is kept as written when it is absolute and refused when any part is relative.
        /// </summary>
        private static bool TryEncodeReference(string formula, ref int index, int row, int column, ref Writer writer, ref bool relative) {
            int firstEnd = SkipWord(formula, index);
            if (firstEnd == index) return false;
            bool range = firstEnd < formula.Length && formula[firstEnd] == ':';
            int secondStart = firstEnd + 1;
            int secondEnd = range ? SkipWord(formula, secondStart) : firstEnd;
            if (range && secondEnd == secondStart) return false;
            int end = range ? secondEnd : firstEnd;
            // A range chain, a 3-D reference, a spill or a call written after a reference is no plain reference.
            if (end < formula.Length && (formula[end] == ':' || formula[end] == '!' || formula[end] == '#' || formula[end] == '('
                || formula[end] == '[' || IsWordCharacter(formula[end]))) return false;

            if (!TryReadCell(formula, index, firstEnd, out Corner first)) {
                // Whole columns or rows: their text is their shape only when nothing in them is relative.
                if (!range || !IsAbsoluteWholeLine(formula, index, firstEnd) || !IsAbsoluteWholeLine(formula, secondStart, secondEnd)) return false;
                writer.Append(formula, index, end - index);
                index = end;
                return true;
            }
            Corner second = default;
            if (range && !TryReadCell(formula, secondStart, secondEnd, out second)) return false;
            if (first.Flags == 0 && (!range || second.Flags == 0)) {
                writer.Append(formula, index, end - index);
                index = end;
                return true;
            }
            WriteCorner(ref writer, first, row, column);
            if (range) {
                writer.Append(':');
                WriteCorner(ref writer, second, row, column);
            }
            relative = true;
            index = end;
            return true;
        }

        private static bool IsAbsoluteWholeLine(string formula, int start, int end) {
            // $A or $1: a whole column or row with its anchor. Anything else is relative or no reference at all.
            if (end - start < 2 || formula[start] != '$') return false;
            bool letters = IsAsciiLetter(formula[start + 1]);
            for (int index = start + 1; index < end; index++) {
                char ch = formula[index];
                if (letters ? !IsAsciiLetter(ch) : ch < '0' || ch > '9') return false;
            }
            return true;
        }

        private struct Corner {
            internal int Row;
            internal int Column;
            internal byte Flags;
        }

        /// <summary>Reads <c>[$]letters[$]digits</c> as ExcelA1 reads the same text without its anchors.</summary>
        private static bool TryReadCell(string formula, int start, int end, out Corner corner) {
            corner = default;
            int index = start;
            bool columnAbsolute = index < end && formula[index] == '$';
            if (columnAbsolute) index++;
            int lettersStart = index;
            long cellColumn = 0;
            while (index < end && IsAsciiLetter(formula[index])) {
                cellColumn = cellColumn * 26 + (char.ToUpperInvariant(formula[index]) - 'A' + 1);
                if (cellColumn > ExcelA1.MaxColumns) return false;
                index++;
            }
            if (index == lettersStart) return false;
            bool rowAbsolute = index < end && formula[index] == '$';
            if (rowAbsolute) index++;
            int digitsStart = index;
            long cellRow = 0;
            while (index < end && formula[index] >= '0' && formula[index] <= '9') {
                cellRow = cellRow * 10 + (formula[index] - '0');
                if (cellRow > ExcelA1.MaxRows) return false;
                index++;
            }
            if (index == digitsStart || index != end || cellRow <= 0) return false;
            corner.Row = (int)cellRow;
            corner.Column = (int)cellColumn;
            corner.Flags = (byte)((rowAbsolute ? 0 : RowRelative) | (columnAbsolute ? 0 : ColumnRelative));
            return true;
        }

        private static void WriteCorner(ref Writer writer, Corner corner, int row, int column) {
            writer.Append(CellMarker);
            WritePart(ref writer, corner.Row, row, (corner.Flags & RowRelative) != 0);
            WritePart(ref writer, corner.Column, column, (corner.Flags & ColumnRelative) != 0);
        }

        private static void WritePart(ref Writer writer, int value, int anchor, bool relative) {
            if (!relative) {
                writer.Append('A');
                writer.AppendNumber(value);
                return;
            }
            int offset = value - anchor;
            writer.Append(offset < 0 ? 'N' : 'P');
            writer.AppendNumber(offset < 0 ? -offset : offset);
        }

        /// <summary>One corner of a shape reference: each coordinate is an absolute index or an offset from the evaluating cell.</summary>
        internal readonly struct ShapeCorner {
            internal ShapeCorner(int row, int column, byte flags) {
                Row = row;
                Column = column;
                Flags = flags;
            }

            internal readonly int Row;
            internal readonly int Column;
            internal readonly byte Flags;

            /// <summary>The corner's position for the cell at <paramref name="anchorRow"/>, <paramref name="anchorColumn"/>; false outside the sheet.</summary>
            internal bool TryResolve(int anchorRow, int anchorColumn, out int row, out int column) {
                row = (Flags & RowRelative) != 0 ? anchorRow + Row : Row;
                column = (Flags & ColumnRelative) != 0 ? anchorColumn + Column : Column;
                return anchorRow > 0 && anchorColumn > 0
                    && row > 0 && column > 0 && row <= ExcelA1.MaxRows && column <= ExcelA1.MaxColumns;
            }
        }

        /// <summary>Whether <paramref name="text"/>, trimmed, is a shape cell or cell range.</summary>
        internal static bool IsShapeReference(string text) {
            for (int index = 0; index < text.Length; index++) {
                char ch = text[index];
                if (ch == CellMarker) return true;
                if (!char.IsWhiteSpace(ch)) return false;
            }
            return false;
        }

        /// <summary>Reads a shape cell, or a shape range when <paramref name="isRange"/> comes back true; the whole trimmed text must be one.</summary>
        internal static bool TryDecode(string text, out ShapeCorner first, out ShapeCorner second, out bool isRange) {
            first = second = default;
            isRange = false;
            int start = 0, end = text.Length;
            while (start < end && char.IsWhiteSpace(text[start])) start++;
            while (end > start && char.IsWhiteSpace(text[end - 1])) end--;
            int index = start;
            if (!TryDecodeCorner(text, ref index, end, out first)) return false;
            if (index == end) return true;
            if (text[index] != ':') return false;
            index++;
            if (!TryDecodeCorner(text, ref index, end, out second) || index != end) return false;
            isRange = true;
            return true;
        }

        private static bool TryDecodeCorner(string text, ref int index, int end, out ShapeCorner corner) {
            corner = default;
            if (index >= end || text[index] != CellMarker) return false;
            index++;
            if (!TryDecodePart(text, ref index, end, out int row, out bool rowRelative)
                || !TryDecodePart(text, ref index, end, out int column, out bool columnRelative)) return false;
            corner = new ShapeCorner(row, column, (byte)((rowRelative ? RowRelative : 0) | (columnRelative ? ColumnRelative : 0)));
            return true;
        }

        private static bool TryDecodePart(string text, ref int index, int end, out int value, out bool relative) {
            value = 0;
            relative = false;
            if (index >= end) return false;
            char kind = text[index++];
            if (kind != 'A' && kind != 'P' && kind != 'N') return false;
            int digitsStart = index;
            while (index < end && text[index] >= '0' && text[index] <= '9' && index - digitsStart < 8) {
                value = value * 10 + (text[index] - '0');
                index++;
            }
            if (index == digitsStart) return false;
            relative = kind != 'A';
            if (kind == 'N') value = -value;
            return true;
        }

#if NET9_0_OR_GREATER
        private static readonly HashSet<string>.AlternateLookup<ReadOnlySpan<char>> ShapeFunctionLookup =
            ShapeFunctions.GetAlternateLookup<ReadOnlySpan<char>>();
#endif

        private static bool IsShapeFunction(string formula, int start, int end) {
            const string futurePrefix = "_xlfn.";
            const string worksheetPrefix = "_xlws.";
            if (end - start > futurePrefix.Length && string.Compare(formula, start, futurePrefix, 0, futurePrefix.Length, StringComparison.OrdinalIgnoreCase) == 0)
                start += futurePrefix.Length;
            if (end - start > worksheetPrefix.Length && string.Compare(formula, start, worksheetPrefix, 0, worksheetPrefix.Length, StringComparison.OrdinalIgnoreCase) == 0)
                start += worksheetPrefix.Length;
#if NET9_0_OR_GREATER
            return ShapeFunctionLookup.Contains(formula.AsSpan(start, end - start));
#else
            return ShapeFunctions.Contains(formula.Substring(start, end - start));
#endif
        }

        private static bool TryCopyNumberOrRows(string formula, ref int index, ref Writer writer) {
            int start = index;
            int cursor = index;
            while (cursor < formula.Length && (char.IsDigit(formula[cursor]) || formula[cursor] == '.')) cursor++;
            if (cursor < formula.Length && (formula[cursor] == 'e' || formula[cursor] == 'E')) {
                int exponent = cursor + 1;
                if (exponent < formula.Length && (formula[exponent] == '+' || formula[exponent] == '-')) exponent++;
                int digits = exponent;
                while (exponent < formula.Length && char.IsDigit(formula[exponent])) exponent++;
                if (exponent == digits) return false;
                cursor = exponent;
            }
            // Digits running into letters, or a relative whole-row range such as 1:3, are no number.
            if (cursor < formula.Length && (IsWordCharacter(formula[cursor]) || formula[cursor] == ':' || formula[cursor] == '!')) return false;
            writer.Append(formula, start, cursor - start);
            index = cursor;
            return true;
        }

        private static string? MatchErrorLiteral(string formula, int index) {
            foreach (string error in ErrorLiterals) {
                if (formula.Length - index >= error.Length
                    && string.Compare(formula, index, error, 0, error.Length, StringComparison.OrdinalIgnoreCase) == 0) return error;
            }
            return null;
        }

        private static int SkipString(string formula, int index) {
            for (int cursor = index + 1; cursor < formula.Length; cursor++) {
                if (formula[cursor] != '"') continue;
                if (cursor + 1 < formula.Length && formula[cursor + 1] == '"') { cursor++; continue; }
                return cursor + 1;
            }
            return -1;
        }

        private static int SkipQuoted(string formula, int index) {
            for (int cursor = index + 1; cursor < formula.Length; cursor++) {
                if (formula[cursor] != '\'') continue;
                if (cursor + 1 < formula.Length && formula[cursor + 1] == '\'') { cursor++; continue; }
                return cursor + 1;
            }
            return -1;
        }

        private static int SkipArrayConstant(string formula, int index) {
            for (int cursor = index + 1; cursor < formula.Length; cursor++) {
                char ch = formula[cursor];
                if (ch == '"') {
                    cursor = SkipString(formula, cursor);
                    if (cursor < 0) return -1;
                    cursor--;
                    continue;
                }
                if (ch == '{' || ch == CellMarker) return -1;
                if (ch == '}') return cursor + 1;
            }
            return -1;
        }

        private static int SkipWord(string formula, int index) {
            while (index < formula.Length && IsWordCharacter(formula[index])) index++;
            return index;
        }

        private static bool IsWordCharacter(char ch) => char.IsLetterOrDigit(ch) || ch == '_' || ch == '.' || ch == '$' || ch == '\\';

        private static bool IsAsciiLetter(char ch) => (ch >= 'A' && ch <= 'Z') || (ch >= 'a' && ch <= 'z');

        private static bool IsWord(string formula, int start, int end, string word) =>
            end - start == word.Length && string.Compare(formula, start, word, 0, word.Length, StringComparison.OrdinalIgnoreCase) == 0;

        private struct Writer {
            internal char[] Buffer;
            internal int Length;

            internal Writer(char[] buffer, int capacity) {
                Buffer = buffer.Length >= capacity ? buffer : new char[Math.Max(capacity, buffer.Length * 2)];
                Length = 0;
            }

            internal void Append(char ch) {
                Ensure(1);
                Buffer[Length++] = ch;
            }

            internal void Append(string text, int start, int count) {
                Ensure(count);
                text.CopyTo(start, Buffer, Length, count);
                Length += count;
            }

            internal void AppendNumber(int value) {
                Ensure(11);
                if (value == 0) {
                    Buffer[Length++] = '0';
                    return;
                }
                int digits = 0;
                for (int remaining = value; remaining > 0; remaining /= 10) digits++;
                for (int position = Length + digits - 1; value > 0; value /= 10) Buffer[position--] = (char)('0' + value % 10);
                Length += digits;
            }

            private void Ensure(int count) {
                if (Length + count <= Buffer.Length) return;
                char[] grown = new char[Math.Max(Buffer.Length * 2, Length + count)];
                Array.Copy(Buffer, grown, Length);
                Buffer = grown;
            }
        }
    }
}
