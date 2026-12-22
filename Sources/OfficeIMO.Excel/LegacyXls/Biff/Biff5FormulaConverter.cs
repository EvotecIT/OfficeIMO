namespace OfficeIMO.Excel.LegacyXls.Biff {
    /// <summary>
    /// Rewrites Excel 5.0/95 parsed expressions to BIFF8 tokens for the shared formula reader. The generations share
    /// the operators and the function table; strings, references, names and array constants have their own layouts.
    /// </summary>
    internal sealed class Biff5FormulaConverter {
        /// <summary>An EXTERNSHEET index no workbook defines, so the reader reports the reference as unresolved.</summary>
        private const ushort UnresolvedExternSheet = ushort.MaxValue;

        /// <summary>A SUPBOOK index no BIFF5 workbook has. The reference formatter treats it as the workbook itself.</summary>
        private const ushort OwnWorkbook = ushort.MaxValue;
        private const int LastRowMask = 0x3fff;

        private readonly Encoding _encoding;
        private readonly List<BiffExternSheetReference> _externSheets;
        private readonly Dictionary<uint, ushort> _sheetSpans = new Dictionary<uint, ushort>();

        /// <param name="encoding">Encoding of the workbook's byte strings.</param>
        /// <param name="externSheets">The table BIFF8 references index into. BIFF5 stores sheet tabs in each token, so the converter fills it.</param>
        internal Biff5FormulaConverter(Encoding encoding, List<BiffExternSheetReference> externSheets) {
            _encoding = encoding;
            _externSheets = externSheets;
        }

        /// <summary>Decodes the byte string of a STRING record, which has a two-byte length and no option flags.</summary>
        internal string ReadString(IReadOnlyList<byte[]> payloads) {
            byte[] bytes = payloads.Count == 1 ? payloads[0] : payloads.SelectMany(payload => payload).ToArray();
            int length = BiffRecordReader.ReadUInt16(bytes, 0);
            if (2 + length > bytes.Length) throw new InvalidDataException("Unexpected end of BIFF byte string characters.");
            return Decode(bytes, 2, length);
        }

        internal string ReadName(byte[] payload, ref int offset, int byteCount) {
            if (offset + byteCount > payload.Length) throw new InvalidDataException("Unexpected end of BIFF byte string characters.");
            string name = Decode(payload, offset, byteCount);
            offset += byteCount;
            return name;
        }

        /// <summary>
        /// Converts the length-prefixed expression at <paramref name="expressionOffset"/> and the array constants after it.
        /// The bytes before the expression are kept. A token that cannot be converted ends the result, so the reader
        /// reports that token and the cell keeps its saved value.
        /// </summary>
        /// <param name="payload">Record payload or expression.</param>
        /// <param name="expressionOffset">Offset of the two-byte expression length.</param>
        /// <param name="row">Zero-based row that relative references of a shared formula start from.</param>
        /// <param name="column">Zero-based column that relative references of a shared formula start from.</param>
        internal byte[] Convert(byte[] payload, int expressionOffset, int row, int column) {
            if (expressionOffset + 2 > payload.Length) return payload;
            int length = BiffRecordReader.ReadUInt16(payload, expressionOffset);
            int position = expressionOffset + 2;
            int end = position + length;
            if (length == 0 || end > payload.Length) return payload;

            int extraPosition = end;
            using var output = new MemoryStream(payload.Length * 2);
            using var extra = new MemoryStream();
            output.Write(payload, 0, expressionOffset + 2);
            while (position < end) {
                byte token = payload[position++];
                if (!TryConvertToken(payload, token, ref position, end, ref extraPosition, output, extra, row, column)) {
                    output.WriteByte(token);
                    break;
                }
            }

            int convertedLength = checked((int)output.Length - expressionOffset - 2);
            if (convertedLength > ushort.MaxValue) return payload;
            extra.WriteTo(output);
            byte[] converted = output.ToArray();
            converted[expressionOffset] = (byte)convertedLength;
            converted[expressionOffset + 1] = (byte)(convertedLength >> 8);
            return converted;
        }

        private bool TryConvertToken(byte[] source, byte token, ref int position, int end, ref int extraPosition,
            Stream output, Stream extra, int row, int column) {
            int remaining = end - position;
            byte operandClass = (byte)(token & 0x60);
            int kind = token < 0x20 ? token : 0x20 | (token & 0x1f);
            int width;
            switch (kind) {
                case 0x01: // PtgExp and PtgTbl
                case 0x02:
                    return TryCopy(source, token, ref position, end, 4, output);
                case >= 0x03 and <= 0x16:
                    output.WriteByte(token);
                    return true;
                case 0x17:
                    if (remaining < 1 || remaining < 1 + source[position]) return false;
                    if (!TryDecode(source, position + 1, source[position], out string text)) return false;
                    position += 1 + source[position];
                    output.WriteByte(token);
                    output.WriteByte(checked((byte)text.Length));
                    WriteWideCharacters(output, text);
                    return true;
                case 0x19:
                    if (remaining < 3) return false;
                    width = 3;
                    if (source[position] == 0x04) width += (BiffRecordReader.ReadUInt16(source, position + 1) + 1) * 2;
                    return TryCopy(source, token, ref position, end, width, output);
                case 0x1c:
                case 0x1d:
                    return TryCopy(source, token, ref position, end, 1, output);
                case 0x1e:
                case 0x21:
                    return TryCopy(source, token, ref position, end, 2, output);
                case 0x1f:
                    return TryCopy(source, token, ref position, end, 8, output);
                case 0x20:
                    return TryCopy(source, token, ref position, end, 7, output)
                        && TryConvertArrayConstant(source, ref extraPosition, extra);
                case 0x22:
                    return TryCopy(source, token, ref position, end, 3, output);
                case 0x23:
                    if (remaining < 14) return false;
                    WriteName(output, token, BiffRecordReader.ReadUInt16(source, position));
                    position += 14;
                    return true;
                case 0x24:
                case 0x2a:
                case 0x2c:
                    if (remaining < 3) return false;
                    // A shared formula's offsets wrap at the BIFF5 sheet edge, so they are resolved here.
                    output.WriteByte(kind == 0x2c ? (byte)(operandClass | 0x04) : token);
                    WriteReference(source, position, position + 2, output, kind == 0x2c, row, column);
                    position += 3;
                    return true;
                case 0x25:
                case 0x2b:
                case 0x2d:
                    if (remaining < 6) return false;
                    output.WriteByte(kind == 0x2d ? (byte)(operandClass | 0x05) : token);
                    WriteArea(source, position, output, kind == 0x2d, row, column);
                    position += 6;
                    return true;
                case 0x26: // Memory tokens repeat what the tokens after them say, so they are left out.
                case 0x27:
                case 0x28:
                    if (remaining < 6) return false;
                    position += 6;
                    if (kind != 0x26) return true;
                    if (extraPosition + 2 > source.Length) return false;
                    extraPosition += 2 + BiffRecordReader.ReadUInt16(source, extraPosition) * 6;
                    return extraPosition <= source.Length;
                case 0x29:
                case 0x2e:
                case 0x2f:
                    if (remaining < 2) return false;
                    position += 2;
                    return true;
                case 0x39:
                    if (remaining < 24) return false;
                    ushort nameIndex = BiffRecordReader.ReadUInt16(source, position + 10);
                    if (IsOwnWorkbook(source, position)) {
                        WriteName(output, (byte)(operandClass | 0x03), nameIndex);
                    } else {
                        output.WriteByte(token);
                        WriteUInt16(output, UnresolvedExternSheet);
                        WriteUInt16(output, nameIndex);
                        WriteUInt16(output, 0);
                    }

                    position += 24;
                    return true;
                case 0x3a:
                case 0x3c:
                    if (remaining < 17) return false;
                    output.WriteByte(token);
                    WriteUInt16(output, MapSheets(source, position));
                    WriteReference(source, position + 14, position + 16, output, relativeOffsets: false, row, column);
                    position += 17;
                    return true;
                case 0x3b:
                case 0x3d:
                    if (remaining < 20) return false;
                    output.WriteByte(token);
                    WriteUInt16(output, MapSheets(source, position));
                    WriteArea(source, position + 14, output, relativeOffsets: false, row, column);
                    position += 20;
                    return true;
                default:
                    return false;
            }
        }

        /// <summary>The own workbook has a negative EXTERNSHEET index, and the token stores its sheet tabs.</summary>
        private static bool IsOwnWorkbook(byte[] source, int position) => (source[position + 1] & 0x80) != 0;

        private ushort MapSheets(byte[] source, int position) {
            // Other workbooks need the EXTERNSHEET and EXTERNNAME records of the sheet, which are not imported.
            if (!IsOwnWorkbook(source, position)) return UnresolvedExternSheet;
            ushort first = BiffRecordReader.ReadUInt16(source, position + 10);
            ushort last = BiffRecordReader.ReadUInt16(source, position + 12);
            uint key = (uint)(first << 16) | last;
            if (_sheetSpans.TryGetValue(key, out ushort index)) return index;
            if (_externSheets.Count >= UnresolvedExternSheet) return UnresolvedExternSheet;

            index = (ushort)_externSheets.Count;
            _externSheets.Add(new BiffExternSheetReference(OwnWorkbook, unchecked((short)first), unchecked((short)last)));
            _sheetSpans.Add(key, index);
            return index;
        }

        private static void WriteReference(byte[] source, int rowOffset, int columnOffset, Stream output, bool relativeOffsets, int row, int column) {
            ushort rowBits = BiffRecordReader.ReadUInt16(source, rowOffset);
            WriteUInt16(output, (ushort)ResolveRow(rowBits, relativeOffsets, row));
            WriteUInt16(output, (ushort)(ResolveColumn(source[columnOffset], rowBits, relativeOffsets, column) | (rowBits & 0xc000)));
        }

        private static void WriteArea(byte[] source, int offset, Stream output, bool relativeOffsets, int row, int column) {
            ushort firstBits = BiffRecordReader.ReadUInt16(source, offset);
            ushort lastBits = BiffRecordReader.ReadUInt16(source, offset + 2);
            int firstRow = ResolveRow(firstBits, relativeOffsets, row);
            int lastRow = ResolveRow(lastBits, relativeOffsets, row);
            // Whole columns end at row 16384 in BIFF5 and at row 65536 in BIFF8.
            if (firstRow == 0 && lastRow == LastRowMask) lastRow = ushort.MaxValue;
            WriteUInt16(output, (ushort)firstRow);
            WriteUInt16(output, (ushort)lastRow);
            WriteUInt16(output, (ushort)(ResolveColumn(source[offset + 4], firstBits, relativeOffsets, column) | (firstBits & 0xc000)));
            WriteUInt16(output, (ushort)(ResolveColumn(source[offset + 5], lastBits, relativeOffsets, column) | (lastBits & 0xc000)));
        }

        private static int ResolveRow(ushort rowBits, bool relativeOffsets, int row) =>
            relativeOffsets && (rowBits & 0x8000) != 0 ? (row + rowBits) & LastRowMask : rowBits & LastRowMask;

        private static int ResolveColumn(byte value, ushort rowBits, bool relativeOffsets, int column) =>
            relativeOffsets && (rowBits & 0x4000) != 0 ? (column + value) & 0xff : value;

        private bool TryConvertArrayConstant(byte[] source, ref int position, Stream extra) {
            if (position + 3 > source.Length) return false;
            // BIFF5 stores the counts themselves, with 0 for 256 columns. BIFF8 stores them minus one.
            int columns = source[position] == 0 ? 256 : source[position];
            int rows = BiffRecordReader.ReadUInt16(source, position + 1);
            if (rows == 0) return false;
            position += 3;
            extra.WriteByte((byte)(columns - 1));
            WriteUInt16(extra, (ushort)(rows - 1));
            for (int index = 0; index < rows * columns; index++) {
                if (position >= source.Length) return false;
                if (source[position] != 0x02) {
                    if (position + 9 > source.Length) return false;
                    extra.Write(source, position, 9);
                    position += 9;
                    continue;
                }

                if (position + 2 > source.Length || position + 2 + source[position + 1] > source.Length) return false;
                if (!TryDecode(source, position + 2, source[position + 1], out string text)) return false;
                position += 2 + source[position + 1];
                extra.WriteByte(0x02);
                WriteUInt16(extra, (ushort)text.Length);
                WriteWideCharacters(extra, text);
            }

            return true;
        }

        private string Decode(byte[] bytes, int offset, int count) =>
            TryDecode(bytes, offset, count, out string text)
                ? text
                : throw new InvalidDataException("A BIFF byte string has characters its code page does not define.");

        private bool TryDecode(byte[] bytes, int offset, int count, out string text) {
            try {
                text = _encoding.GetString(bytes, offset, count);
                return true;
            } catch (DecoderFallbackException) {
                text = string.Empty;
                return false;
            }
        }

        private static bool TryCopy(byte[] source, byte token, ref int position, int end, int count, Stream output) {
            if (count > end - position) return false;
            output.WriteByte(token);
            output.Write(source, position, count);
            position += count;
            return true;
        }

        private static void WriteName(Stream output, byte token, ushort nameIndex) {
            output.WriteByte(token);
            WriteUInt16(output, nameIndex);
            WriteUInt16(output, 0);
        }

        private static void WriteWideCharacters(Stream output, string text) {
            output.WriteByte(0x01);
            byte[] bytes = Encoding.Unicode.GetBytes(text);
            output.Write(bytes, 0, bytes.Length);
        }

        private static void WriteUInt16(Stream output, ushort value) {
            output.WriteByte((byte)value);
            output.WriteByte((byte)(value >> 8));
        }
    }
}
