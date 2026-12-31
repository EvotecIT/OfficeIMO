using OfficeIMO.Excel.LegacyXls.Biff;
using System.Globalization;
using OfficeIMO.Excel.Xlsb.Model;

namespace OfficeIMO.Excel.Xlsb.Biff12 {
    /// <summary>
    /// Decodes the common scalar BIFF12 formula-token subset used by normal worksheet formulas.
    /// Unsupported tokens return false so callers can retain the token bytes and cached value.
    /// </summary>
    internal static class XlsbFormulaTextReader {
        private const int ComparisonPrecedence = 0;
        private const int ConcatenationPrecedence = 1;
        private const int AdditivePrecedence = 2;
        private const int MultiplicativePrecedence = 3;
        private const int PowerPrecedence = 4;
        private const int UnaryPrecedence = 5;
        private const int PercentPrecedence = 6;
        private const int UnionPrecedence = 7;
        private const int IntersectionPrecedence = 8;
        private const int RangePrecedence = 9;
        private const int AtomPrecedence = 10;

        // Excel shows up to 8,192 characters. Joining more than a few times that many only serves damaged files.
        private const int MaximumTextLength = 32_768;

        /// <remarks>extra is the formula's rgcb. The data of PtgArray, PtgMemArea and PtgList tokens is read from it in token order.</remarks>
        internal static bool TryRead(byte[] tokens, out string? formulaText, XlsbWorkbook? workbook = null, int sheetIndex = -1, byte[]? extra = null, bool definesName = false,
            Func<uint, string?>? pivotName = null) {
            ArgumentNullException.ThrowIfNull(tokens);

            formulaText = null;
            var stack = new Stack<FormulaExpression>();
            int offset = 0;
            int extraOffset = 0;
            bool readExtra = false;
            while (offset < tokens.Length) {
                byte token = tokens[offset++];
                switch (token) {
                    case 0x03:
                        if (!ApplyBinary(stack, "+", AdditivePrecedence)) return false;
                        break;
                    case 0x04:
                        if (!ApplyBinary(stack, "-", AdditivePrecedence)) return false;
                        break;
                    case 0x05:
                        if (!ApplyBinary(stack, "*", MultiplicativePrecedence)) return false;
                        break;
                    case 0x06:
                        if (!ApplyBinary(stack, "/", MultiplicativePrecedence)) return false;
                        break;
                    case 0x07:
                        if (!ApplyBinary(stack, "^", PowerPrecedence)) return false;
                        break;
                    case 0x08:
                        if (!ApplyBinary(stack, "&", ConcatenationPrecedence)) return false;
                        break;
                    case 0x09:
                        if (!ApplyBinary(stack, "<", ComparisonPrecedence)) return false;
                        break;
                    case 0x0A:
                        if (!ApplyBinary(stack, "<=", ComparisonPrecedence)) return false;
                        break;
                    case 0x0B:
                        if (!ApplyBinary(stack, "=", ComparisonPrecedence)) return false;
                        break;
                    case 0x0C:
                        if (!ApplyBinary(stack, ">=", ComparisonPrecedence)) return false;
                        break;
                    case 0x0D:
                        if (!ApplyBinary(stack, ">", ComparisonPrecedence)) return false;
                        break;
                    case 0x0E:
                        if (!ApplyBinary(stack, "<>", ComparisonPrecedence)) return false;
                        break;
                    case 0x0F:
                        if (!ApplyBinary(stack, " ", IntersectionPrecedence)) return false;
                        break;
                    case 0x10:
                        if (!ApplyBinary(stack, ",", UnionPrecedence)) return false;
                        break;
                    case 0x11:
                        if (!ApplyBinary(stack, ":", RangePrecedence)) return false;
                        break;
                    case 0x12:
                    case 0x13:
                        if (!ApplyUnary(stack, token == 0x12 ? "+" : "-")) return false;
                        break;
                    case 0x14:
                        if (stack.Count < 1) return false;
                        FormulaExpression percent = stack.Pop();
                        bool percentParenthesized = percent.Precedence < PercentPrecedence;
                        stack.Push(new FormulaExpression(
                            Parenthesize(percent, PercentPrecedence) + "%",
                            PercentPrecedence,
                            !percentParenthesized && percent.HasUngroupedUnion));
                        break;
                    case 0x15:
                        if (stack.Count < 1) return false;
                        stack.Push(new FormulaExpression("(" + stack.Pop().Text + ")", AtomPrecedence));
                        break;
                    case 0x16:
                        stack.Push(new FormulaExpression(string.Empty, AtomPrecedence));
                        break;
                    case 0x17:
                        if (!TryReadFormulaString(tokens, ref offset, out string? text)) return false;
                        stack.Push(new FormulaExpression(QuoteFormulaString(text!), AtomPrecedence));
                        break;
                    case 0x18 when pivotName != null && offset < tokens.Length && tokens[offset] == 0x1D:
                        // PtgSxName: a field or an item in the formula of a pivot table.
                        offset++;
                        if (!TryReadUInt32(tokens, ref offset, out uint pivotIndex) || pivotName(pivotIndex) is not string pivotText) return false;
                        stack.Push(new FormulaExpression(pivotText, AtomPrecedence));
                        break;
                    case 0x18:
                        // PtgList: a structured reference to a table decoded from the workbook's Table parts.
                        int extraStart = extraOffset;
                        if (!Write.XlsbStructuredReferences.TryFormat(tokens, ref offset, workbook, extra, ref extraOffset, out string? list)) return false;
                        readExtra |= extraOffset != extraStart;
                        stack.Push(new FormulaExpression(list!, AtomPrecedence));
                        break;
                    case 0x19:
                        if (!TryApplyAttribute(tokens, ref offset, stack)) return false;
                        break;
                    case 0x1C:
                        if (offset >= tokens.Length) return false;
                        stack.Push(new FormulaExpression(BiffErrorValue.ToText(tokens[offset++]), AtomPrecedence));
                        break;
                    case 0x1D:
                        if (offset >= tokens.Length) return false;
                        stack.Push(new FormulaExpression(tokens[offset++] == 0 ? "FALSE" : "TRUE", AtomPrecedence));
                        break;
                    case 0x1E:
                        if (!TryReadUInt16(tokens, ref offset, out ushort integer)) return false;
                        stack.Push(new FormulaExpression(integer.ToString(CultureInfo.InvariantCulture), AtomPrecedence));
                        break;
                    case 0x1F:
                        if (!TryReadDouble(tokens, ref offset, out double number)) return false;
                        stack.Push(new FormulaExpression(InvariantNumberText.Get(number), AtomPrecedence));
                        break;
                    case 0x20:
                    case 0x40:
                    case 0x60:
                        if (extra == null || !TrySkip(tokens, ref offset, 14)
                            || !TryReadArrayConstant(extra, ref extraOffset, out string? array)) return false;
                        stack.Push(new FormulaExpression(array!, AtomPrecedence));
                        readExtra = true;
                        break;
                    case 0x21:
                    case 0x41:
                    case 0x61:
                        if (!TryReadUInt16(tokens, ref offset, out ushort fixedFunction)
                            || !ApplyFixedFunction(stack, fixedFunction)) return false;
                        break;
                    case 0x22:
                    case 0x42:
                    case 0x62:
                        if (offset >= tokens.Length) return false;
                        byte parameterCount = tokens[offset++];
                        if (!TryReadUInt16(tokens, ref offset, out ushort functionBits)
                            || !ApplyVariableFunction(stack, parameterCount, functionBits)) return false;
                        break;
                    case 0x23:
                    case 0x43:
                    case 0x63:
                        if (!TryReadUInt32(tokens, ref offset, out uint nameId) || workbook == null || nameId == 0 || nameId > workbook.DefinedNames.Count) return false;
                        var name = workbook.DefinedNames[(int)nameId - 1];
                        // A bare name resolves against the formula's sheet, so a name of another sheet states its own. [0]! stands for
                        // this workbook, where a name of the sheet hides the one meant. Inside the formula of a name, XLSX needs the
                        // sheet for its own names too.
                        string nameText = name.Name;
                        if (name.LocalSheetIndex != uint.MaxValue && (name.LocalSheetIndex != sheetIndex || definesName && !name.BuiltIn)) {
                            if (name.LocalSheetIndex >= workbook.Sheets.Count) return false;
                            nameText = "'" + workbook.Sheets[(int)name.LocalSheetIndex].Name.Replace("'", "''") + "'!" + nameText;
                        }
                        if (name.LocalSheetIndex == uint.MaxValue && workbook.HasLocalNameShadow(name.Name, sheetIndex)) nameText = "[0]!" + nameText;
                        stack.Push(new FormulaExpression(nameText, AtomPrecedence,
                            futureFunction: XlsbFutureFunctions.IsFutureFunctionName(name),
                            callable: name.IsSimpleName || XlsbFutureFunctions.IsDeclaredNameRecord(name)));
                        break;
                    case 0x3A:
                    case 0x5A:
                    case 0x7A:
                    case 0x3B:
                    case 0x5B:
                    case 0x7B:
                        if (!TryReadSheets(tokens, ref offset, workbook, out string? sheets)) return false;
                        string? local;
                        if (!((token & 0x1F) == 0x1B ? TryReadArea(tokens, ref offset, out local) : TryReadReference(tokens, ref offset, out local))) return false;
                        stack.Push(new FormulaExpression(sheets == null ? "#REF!" : sheets + local, AtomPrecedence));
                        break;
                    // The cells of a reference were deleted: PtgRefErr, PtgAreaErr, PtgRefErr3d and PtgAreaErr3d.
                    case 0x2A:
                    case 0x4A:
                    case 0x6A:
                    case 0x2B:
                    case 0x4B:
                    case 0x6B:
                        if (!TrySkip(tokens, ref offset, (token & 0x1F) == 0x0A ? 6 : 12)) return false;
                        stack.Push(new FormulaExpression("#REF!", AtomPrecedence));
                        break;
                    case 0x3C:
                    case 0x5C:
                    case 0x7C:
                    case 0x3D:
                    case 0x5D:
                    case 0x7D:
                        if (!TryReadSheets(tokens, ref offset, workbook, out string? remaining) || !TrySkip(tokens, ref offset, (token & 0x1F) == 0x1C ? 6 : 12)) return false;
                        stack.Push(new FormulaExpression(remaining + "#REF!", AtomPrecedence));
                        break;
                    case 0x39:
                    case 0x59:
                    case 0x79:
                        // PtgNameX: a name of another workbook, or an item of a DDE or OLE link.
                        if (!TryReadUInt16(tokens, ref offset, out ushort linkId) || !TryReadUInt32(tokens, ref offset, out uint itemId)
                            || workbook == null || linkId >= workbook.ExternalSheetReferences.Count
                            || workbook.FindExternalLink(workbook.ExternalSheetReferences[linkId])?.NameText(itemId) is not string item) return false;
                        stack.Push(new FormulaExpression(item, AtomPrecedence));
                        break;
                    case 0x29:
                    case 0x49:
                    case 0x69:
                        // PtgMemFunc only announces the length of the reference expression behind it.
                        if (!TrySkip(tokens, ref offset, 2)) return false;
                        break;
                    case 0x26:
                    case 0x46:
                    case 0x66:
                        // PtgMemArea has the cells of that expression too, as a PtgExtraMem (2.5.98.44): a count and 16 bytes for each area.
                        if (extra == null || !TrySkip(tokens, ref offset, 6) || !TryReadUInt32(extra, ref extraOffset, out uint areas)
                            || areas > (uint)(extra.Length - extraOffset) / 16 || !TrySkip(extra, ref extraOffset, (int)areas * 16)) return false;
                        readExtra = true;
                        break;
                    case 0x27:
                    case 0x47:
                    case 0x67:
                    case 0x28:
                    case 0x48:
                    case 0x68:
                        // PtgMemErr: the expression gives an error. PtgMemNoMem: its cells were not worked out.
                        if (!TrySkip(tokens, ref offset, 6)) return false;
                        break;
                    case 0x24:
                    case 0x44:
                    case 0x64:
                        if (!TryReadReference(tokens, ref offset, out string? reference)) return false;
                        stack.Push(new FormulaExpression(reference!, AtomPrecedence));
                        break;
                    case 0x25:
                    case 0x45:
                    case 0x65:
                        if (!TryReadArea(tokens, ref offset, out string? area)) return false;
                        stack.Push(new FormulaExpression(area!, AtomPrecedence));
                        break;
                    default:
                        return false;
                }
                if (stack.Count != 0 && stack.Peek().Text.Length > MaximumTextLength) return false;
            }

            if (stack.Count != 1 || (readExtra && extraOffset != extra!.Length)) return false;
            FormulaExpression result = stack.Pop();
            if (result.IsFutureFunctionName) return false;
            formulaText = result.Text;
            return !string.IsNullOrWhiteSpace(formulaText);
        }

        /// <summary>
        /// Reads the sheets that an XtiIndex stands for as they are in front of a reference, such as 'Data'!, or null when they were
        /// deleted.
        /// </summary>
        private static bool TryReadSheets(byte[] tokens, ref int offset, XlsbWorkbook? workbook, out string? qualifier) {
            qualifier = null;
            if (!TryReadUInt16(tokens, ref offset, out ushort entry) || workbook == null || entry >= workbook.ExternalSheetReferences.Count) return false;
            XlsbExternalSheetReference sheets = workbook.ExternalSheetReferences[entry];
            XlsbExternalLink? link = workbook.FindExternalLink(sheets);
            if (link == null && (sheets.SupportingLinkIndex >= workbook.SelfSupportingLinks.Count || !workbook.SelfSupportingLinks[(int)sheets.SupportingLinkIndex])) return false;
            int first = sheets.FirstSheetIndex, last = sheets.LastSheetIndex;
            if (first == -1 || last == -1) return true;
            if (link != null) return (qualifier = link.SheetQualifier(first, last)) != null;
            if (first < 0 || last < 0 || first >= workbook.Sheets.Count || last >= workbook.Sheets.Count) return false;
            string name = workbook.Sheets[first].Name;
            if (first != last) name += ":" + workbook.Sheets[last].Name;
            qualifier = "'" + name.Replace("'", "''") + "'!";
            return true;
        }

        private static bool TryReadReference(byte[] tokens, ref int offset, out string? reference) {
            reference = null;
            if (!TryReadUInt32(tokens, ref offset, out uint row)
                || !TryReadUInt16(tokens, ref offset, out ushort columnBits)) return false;
            if (row >= 1_048_576) return false;

            int column = columnBits & 0x3FFF;
            if (column >= 16_384) return false;
            bool columnRelative = (columnBits & 0x4000) != 0;
            bool rowRelative = (columnBits & 0x8000) != 0;
            reference = FormatReference(checked((int)row), column, rowRelative, columnRelative);
            return true;
        }

        private static bool TryReadFormulaString(byte[] tokens, ref int offset, out string? value) {
            value = null;
            if (!TryReadUInt16(tokens, ref offset, out ushort characterCount) || characterCount > 255) return false;
            int byteCount = checked(characterCount * 2);
            if (offset > tokens.Length - byteCount) return false;
            value = Encoding.Unicode.GetString(tokens, offset, byteCount);
            offset += byteCount;
            return true;
        }

        private static string QuoteFormulaString(string value) {
            return "\"" + value.Replace("\"", "\"\"") + "\"";
        }

        private static bool TryApplyAttribute(byte[] tokens, ref int offset, Stack<FormulaExpression> stack) {
            if (offset >= tokens.Length) return false;
            byte attribute = tokens[offset++];
            switch (attribute) {
                case 0x01: // PtgAttrSemi
                case 0x02: // PtgAttrIf
                case 0x08: // PtgAttrGoTo
                case 0x40: // PtgAttrSpace
                case 0x41: // PtgAttrSpaceSemi
                case 0x80: // PtgAttrIfError
                    return TrySkip(tokens, ref offset, 2);
                case 0x04: // PtgAttrChoose
                    if (!TryReadUInt16(tokens, ref offset, out ushort offsetCount)) return false;
                    return TrySkip(tokens, ref offset, checked((offsetCount + 1) * 2));
                case 0x10: // PtgAttrSum
                    return TrySkip(tokens, ref offset, 2) && ApplyFunction(stack, "SUM", 1);
                default:
                    return false;
            }
        }

        private static bool TryReadArea(byte[] tokens, ref int offset, out string? area) {
            area = null;
            if (!TryReadUInt32(tokens, ref offset, out uint firstRow)
                || !TryReadUInt32(tokens, ref offset, out uint lastRow)
                || !TryReadUInt16(tokens, ref offset, out ushort firstColumnBits)
                || !TryReadUInt16(tokens, ref offset, out ushort lastColumnBits)) return false;
            if (firstRow >= 1_048_576 || lastRow >= 1_048_576) return false;

            int firstColumn = firstColumnBits & 0x3FFF;
            int lastColumn = lastColumnBits & 0x3FFF;
            if (firstColumn >= 16_384 || lastColumn >= 16_384) return false;
            bool absoluteRows = ((firstColumnBits | lastColumnBits) & 0x8000) == 0, absoluteColumns = ((firstColumnBits | lastColumnBits) & 0x4000) == 0;
            if (absoluteRows && firstRow == 0 && lastRow == 1_048_575) {
                area = FormatWhole(ExcelA1.ColumnIndexToLetters(firstColumn + 1), firstColumnBits) + ":" + FormatWhole(ExcelA1.ColumnIndexToLetters(lastColumn + 1), lastColumnBits);
                return true;
            }
            if (absoluteColumns && firstColumn == 0 && lastColumn == 16_383) {
                area = FormatWhole((firstRow + 1).ToString(CultureInfo.InvariantCulture), firstColumnBits) + ":" + FormatWhole((lastRow + 1).ToString(CultureInfo.InvariantCulture), lastColumnBits);
                return true;
            }
            string first = FormatReference(
                checked((int)firstRow),
                firstColumn,
                (firstColumnBits & 0x8000) != 0,
                (firstColumnBits & 0x4000) != 0);
            string last = FormatReference(
                checked((int)lastRow),
                lastColumn,
                (lastColumnBits & 0x8000) != 0,
                (lastColumnBits & 0x4000) != 0);
            area = first + ":" + last;
            return true;
        }

        // Only one of the two relative flags can be set on a whole column or row.
        private static string FormatWhole(string coordinate, ushort columnBits) => (columnBits & 0xC000) != 0 ? coordinate : "$" + coordinate;

        private static string FormatReference(int zeroBasedRow, int zeroBasedColumn, bool rowRelative, bool columnRelative) {
            int columnNumber = zeroBasedColumn + 1;
            var columnName = new StringBuilder();
            while (columnNumber > 0) {
                columnNumber--;
                columnName.Insert(0, (char)('A' + (columnNumber % 26)));
                columnNumber /= 26;
            }

            return (columnRelative ? string.Empty : "$")
                + columnName
                + (rowRelative ? string.Empty : "$")
                + (zeroBasedRow + 1).ToString(CultureInfo.InvariantCulture);
        }

        private static bool ApplyFixedFunction(Stack<FormulaExpression> stack, ushort functionId) {
            if (!XlsbFunctions.TryGetFixed(functionId, out string? name, out int count)
                || stack.Count < count) return false;
            return ApplyFunction(stack, name!, count);
        }

        private static bool ApplyVariableFunction(Stack<FormulaExpression> stack, byte count, ushort functionBits) {
            if ((functionBits & 0x8000) != 0) return false;
            ushort functionId = (ushort)(functionBits & 0x7FFF);
            if (functionId == 0x00FF) return ApplyFutureFunction(stack, count);
            if (!XlsbFunctions.TryGetName(functionId, out string? name)
                || !XlsbFunctions.IsSupportedArgumentCount(functionId, count)
                || stack.Count < count) return false;
            return ApplyFunction(stack, name!, count);
        }

        // user-defined-or-future-function (2.5.98.10, iftab 0x00FF): the first parameter is the PtgName of a future-function
        // BrtName, of a name that holds a lambda, or of a function the workbook doesn't define. It can also be a LAMBDA call,
        // for a lambda that is called where it is written, or a call that can give a lambda.
        private static bool ApplyFutureFunction(Stack<FormulaExpression> stack, int count) {
            if (count < 1 || stack.Count < count) return false;
            FormulaExpression[] arguments = new FormulaExpression[count];
            for (int index = count - 1; index >= 0; index--) arguments[index] = stack.Pop();
            if (!arguments[0].IsFutureFunctionName && !arguments[0].IsCallable || arguments.Skip(1).Any(argument => argument.IsFutureFunctionName)) return false;
            bool lambda = arguments[0].IsCallable || arguments[0].Text.Equals("_xlfn.LAMBDA", StringComparison.OrdinalIgnoreCase)
                || arguments[0].Text.Equals("_xlfn.LET", StringComparison.OrdinalIgnoreCase);
            stack.Push(new FormulaExpression(XlsbFunctions.ToSpreadsheetName(arguments[0].Text) + "(" + string.Join(",", arguments.Skip(1).Select(argument =>
                argument.HasUngroupedUnion ? "(" + argument.Text + ")" : argument.Text)) + ")", AtomPrecedence, callable: lambda));
            return true;
        }

        /// <summary>Reads a PtgExtraArray (2.5.98.41) as an array constant: columns split by commas, rows by semicolons.</summary>
        private static bool TryReadArrayConstant(byte[] extra, ref int offset, out string? text) {
            text = null;
            if (!TryReadUInt32(extra, ref offset, out uint rows) || !TryReadUInt32(extra, ref offset, out uint columns)
                || rows == 0 || columns == 0 || rows > 1_048_576 || columns > 16_384
                || (ulong)rows * columns > (ulong)(extra.Length - offset)) return false;
            var builder = new StringBuilder("{");
            for (uint row = 0; row < rows; row++) {
                if (row > 0) builder.Append(';');
                for (uint column = 0; column < columns; column++) {
                    if (column > 0) builder.Append(',');
                    if (offset >= extra.Length) return false;
                    switch (extra[offset++]) {
                        case 0x00: // SerNum
                            if (!TryReadDouble(extra, ref offset, out double number)) return false;
                            builder.Append(InvariantNumberText.Get(number));
                            break;
                        case 0x01: // SerStr
                            if (!TryReadFormulaString(extra, ref offset, out string? value)) return false;
                            builder.Append(QuoteFormulaString(value!));
                            break;
                        case 0x02: // SerBool
                            if (offset >= extra.Length) return false;
                            builder.Append(extra[offset++] == 0 ? "FALSE" : "TRUE");
                            break;
                        case 0x04: // SerErr: err, then three reserved bytes
                            if (offset > extra.Length - 4) return false;
                            builder.Append(BiffErrorValue.ToText(extra[offset]));
                            offset += 4;
                            break;
                        default:
                            return false;
                    }
                }
            }
            text = builder.Append('}').ToString();
            return true;
        }

        private static bool ApplyFunction(Stack<FormulaExpression> stack, string name, int count) {
            string[] arguments = new string[count];
            for (int index = count - 1; index >= 0; index--) {
                FormulaExpression argument = stack.Pop();
                arguments[index] = argument.HasUngroupedUnion
                    ? "(" + argument.Text + ")"
                    : argument.Text;
            }

            stack.Push(new FormulaExpression(name + "(" + string.Join(",", arguments) + ")", AtomPrecedence));
            return true;
        }

        private static bool ApplyBinary(Stack<FormulaExpression> stack, string operation, int precedence) {
            if (stack.Count < 2) return false;
            FormulaExpression right = stack.Pop();
            FormulaExpression left = stack.Pop();
            bool leftParenthesized = left.Precedence < precedence;
            bool rightParenthesized = right.Precedence < precedence + 1;
            stack.Push(new FormulaExpression(
                Parenthesize(left, precedence) + operation + Parenthesize(right, precedence + 1),
                precedence,
                operation == ","
                    || (!leftParenthesized && left.HasUngroupedUnion)
                    || (!rightParenthesized && right.HasUngroupedUnion)));
            return true;
        }

        private static bool ApplyUnary(Stack<FormulaExpression> stack, string operation) {
            if (stack.Count < 1) return false;
            FormulaExpression value = stack.Pop();
            bool parenthesized = value.Precedence < UnaryPrecedence;
            stack.Push(new FormulaExpression(
                operation + Parenthesize(value, UnaryPrecedence),
                UnaryPrecedence,
                !parenthesized && value.HasUngroupedUnion));
            return true;
        }

        private static string Parenthesize(FormulaExpression expression, int requiredPrecedence) {
            return expression.Precedence < requiredPrecedence
                ? "(" + expression.Text + ")"
                : expression.Text;
        }

        private static bool TryReadUInt16(byte[] data, ref int offset, out ushort value) {
            if (offset > data.Length - 2) {
                value = 0;
                return false;
            }

            value = (ushort)(data[offset] | (data[offset + 1] << 8));
            offset += 2;
            return true;
        }

        private static bool TryReadUInt32(byte[] data, ref int offset, out uint value) {
            if (offset > data.Length - 4) {
                value = 0;
                return false;
            }

            value = (uint)(data[offset]
                | (data[offset + 1] << 8)
                | (data[offset + 2] << 16)
                | (data[offset + 3] << 24));
            offset += 4;
            return true;
        }

        private static bool TryReadDouble(byte[] data, ref int offset, out double value) {
            if (offset > data.Length - 8) {
                value = 0;
                return false;
            }

            byte[] bytes = new byte[8];
            Buffer.BlockCopy(data, offset, bytes, 0, bytes.Length);
            value = BitConverter.ToDouble(bytes, 0);
            offset += bytes.Length;
            return true;
        }

        private static bool TrySkip(byte[] data, ref int offset, int count) {
            if (count < 0 || offset > data.Length - count) return false;
            offset += count;
            return true;
        }

        private readonly struct FormulaExpression {
            internal FormulaExpression(string text, int precedence, bool hasUngroupedUnion = false, bool futureFunction = false, bool callable = false) {
                Text = text;
                Precedence = precedence;
                HasUngroupedUnion = hasUngroupedUnion;
                IsFutureFunctionName = futureFunction;
                IsCallable = callable;
            }

            /// <summary>A defined name or parameter, which holds a lambda when a formula calls it, a lambda itself, or a call that can give one.</summary>
            internal bool IsCallable { get; }

            /// <summary>A future-function name, which is valid only as the first parameter of iftab 0x00FF.</summary>
            internal bool IsFutureFunctionName { get; }

            internal string Text { get; }

            internal int Precedence { get; }

            internal bool HasUngroupedUnion { get; }
        }
    }
}
