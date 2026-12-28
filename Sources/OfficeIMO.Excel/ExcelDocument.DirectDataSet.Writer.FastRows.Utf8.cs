#if NET8_0_OR_GREATER
using System.Buffers;
using System.Buffers.Binary;
using System.Globalization;
using System.Text;
using OfficeIMO.SharedSource.IO;

namespace OfficeIMO.Excel {
    public partial class ExcelDocument {
        private static partial class DirectDataSetWorkbookWriter {
            /// <summary>
            /// Writes the rows of a cell buffer straight into the worksheet's UTF-8 buffer. The bytes are those the
            /// character path of <see cref="WriteCellValueBuffer"/> writes; the few values it formats itself still go there.
            /// </summary>
            private sealed class BufferedCellWriter {
                // Room for a cell's reference and style and a number or date, or the markup around its text.
                private const int CellBytes = 160;
                private readonly PooledUtf8TextWriter _writer;
                private readonly ExcelCellValueBuffer _cells;
                private readonly ulong[] _references;
                private readonly string?[]? _columnStyles;
                private readonly string _dateStyle;
                private readonly string _timeStyle;
                private readonly Func<DateTimeOffset, DateTime> _dateTimeOffsetWriteStrategy;
                private readonly ExcelDateSystem _dateSystem;
                private readonly DirectSharedStringTable? _sharedStrings;
                private byte[] _bytes = Array.Empty<byte>();
                private int _start;
                private int _position;

                internal BufferedCellWriter(PooledUtf8TextWriter writer, ExcelCellValueBuffer cells, string?[]? columnStyles,
                    string dateStyle, string timeStyle, Func<DateTimeOffset, DateTime> dateTimeOffsetWriteStrategy,
                    ExcelDateSystem dateSystem, DirectSharedStringTable? sharedStrings) {
                    _writer = writer;
                    _cells = cells;
                    _columnStyles = columnStyles;
                    _dateStyle = dateStyle;
                    _timeStyle = timeStyle;
                    _dateTimeOffsetWriteStrategy = dateTimeOffsetWriteStrategy;
                    _dateSystem = dateSystem;
                    _sharedStrings = sharedStrings;
                    _references = new ulong[cells.ColumnCount];
                    for (int index = 0; index < _references.Length; index++) {
                        // One to three letters, with their number in the last byte.
                        string name = ExcelA1.ColumnIndexToLetters(index + 1);
                        ulong letters = (ulong)name.Length << 56;
                        for (int letter = 0; letter < name.Length; letter++) letters |= (ulong)name[letter] << (letter * 8);
                        _references[index] = letters;
                    }
                }

                internal void WriteRow(int rowIndex, int rowNumber, string? attributes) {
                    Reserve(CellBytes);
                    // At most seven digits and the closing quote.
                    Span<byte> digits = stackalloc byte[8];
                    rowNumber.TryFormat(digits, out int digitCount, default, CultureInfo.InvariantCulture);
                    digits[digitCount] = (byte)'"';
                    ulong rowReference = BinaryPrimitives.ReadUInt64LittleEndian(digits);
                    int rowReferenceLength = digitCount + 1;

                    Append("<row r=\""u8);
                    BinaryPrimitives.WriteUInt64LittleEndian(_bytes.AsSpan(_position), rowReference);
                    _position += rowReferenceLength;
                    if (attributes != null) {
                        Commit();
                        _writer.Write(attributes);
                        Reserve(CellBytes);
                    }
                    _bytes[_position++] = (byte)'>';

                    ulong[] references = _references;
                    int end = _cells.GetEndCellIndex(rowIndex);
                    for (int cellIndex = _cells.GetFirstCellIndex(rowIndex); cellIndex < end; cellIndex++) {
                        if (_bytes.Length - _position < CellBytes) {
                            Commit();
                            Reserve(CellBytes);
                        }

                        int column = _cells.GetColumn(cellIndex) - 1;
                        ExcelBufferedCell cell = _cells.GetCell(cellIndex);
                        Span<byte> output = _bytes.AsSpan(_position, 24);
                        ulong reference = references[column];
                        "<c r=\""u8.CopyTo(output);
                        BinaryPrimitives.WriteUInt32LittleEndian(output.Slice(6), (uint)reference);
                        int length = 6 + (int)(reference >> 56);
                        BinaryPrimitives.WriteUInt64LittleEndian(output.Slice(length), rowReference);
                        _position += length + rowReferenceLength;
                        WriteStyle(cell, _cells.GetStyle(cellIndex), column);
                        WriteValue(cell);
                    }

                    if (_bytes.Length - _position < CellBytes) {
                        Commit();
                        Reserve(CellBytes);
                    }
                    Append("</row>"u8);
                    Commit();
                }

                // Every written cell passes the methods below, so they are compiled optimized from the first call.
                [System.Runtime.CompilerServices.MethodImpl(System.Runtime.CompilerServices.MethodImplOptions.AggressiveOptimization)]
                private void WriteStyle(in ExcelBufferedCell cell, uint style, int column) {
                    if (style != 0U) {
                        Append(" s=\""u8);
                        style.TryFormat(_bytes.AsSpan(_position), out int written, default, CultureInfo.InvariantCulture);
                        _position += written;
                        _bytes[_position++] = (byte)'"';
                        return;
                    }

                    string? attribute = _columnStyles?[column] ?? cell.Kind switch {
                        ExcelBufferedCellKind.DateTime => _dateStyle,
                        ExcelBufferedCellKind.Value => GetBufferedValueStyle(cell.Reference, _dateStyle, _timeStyle),
                        _ => null
                    };
                    if (attribute != null) _position += Encoding.UTF8.GetBytes(attribute, _bytes.AsSpan(_position));
                }

                [System.Runtime.CompilerServices.MethodImpl(System.Runtime.CompilerServices.MethodImplOptions.AggressiveOptimization)]
                private void WriteValue(in ExcelBufferedCell cell) {
                    switch (cell.Kind) {
                        case ExcelBufferedCellKind.Text:
                            WriteText((string)cell.Reference!);
                            break;
                        case ExcelBufferedCellKind.Number:
                            _position += WriteUtf8NumberCell(_bytes.AsSpan(_position), cell.NumberValue);
                            break;
                        case ExcelBufferedCellKind.DateTime:
                            _position += WriteUtf8DateTimeCell(_bytes.AsSpan(_position), cell.DateTimeValue, _dateSystem);
                            break;
                        case ExcelBufferedCellKind.Int32:
                        case ExcelBufferedCellKind.Int64 when ExcelExactNumber.FitsNumberCell(cell.Bits):
                            _position += WriteUtf8NumberCell(_bytes.AsSpan(_position), cell.Bits);
                            break;
                        case ExcelBufferedCellKind.Boolean:
                            Append(cell.Bits != 0L ? " t=\"b\"><v>1</v></c>"u8 : " t=\"b\"><v>0</v></c>"u8);
                            break;
                        case ExcelBufferedCellKind.Blank:
                        case ExcelBufferedCellKind.StyleOnly:
                            Append("/>"u8);
                            break;
                        case ExcelBufferedCellKind.Formula:
                            WriteFormula((string)cell.Reference!, calculateCell: cell.Bits != 0L);
                            break;
                        default:
                            Commit();
                            WriteCellValue(_writer, cell.ToValue(), _dateTimeOffsetWriteStrategy, _dateSystem, _sharedStrings);
                            Reserve(CellBytes);
                            break;
                    }
                }

                [System.Runtime.CompilerServices.MethodImpl(System.Runtime.CompilerServices.MethodImplOptions.AggressiveOptimization)]
                private void WriteText(string text) {
                    if (_sharedStrings != null && _sharedStrings.TryGetIndex(text, out int index)) {
                        Append(" t=\"s\"><v>"u8);
                        index.TryFormat(_bytes.AsSpan(_position), out int written, default, CultureInfo.InvariantCulture);
                        _position += written;
                        Append("</v></c>"u8);
                        return;
                    }

                    if (text.Length <= Utf8TextLimit && IsPlainUtf8Text(text)) {
                        int room = GetUtf8InlineTextBytes(text.Length);
                        if (_bytes.Length - _position < room) {
                            Commit();
                            Reserve(room);
                        }
                        _position += WriteUtf8InlineText(_bytes.AsSpan(_position), text);
                        return;
                    }

                    Commit();
                    WriteStringCell(_writer, text, validateLength: true);
                    Reserve(CellBytes);
                }

                private void WriteFormula(string formula, bool calculateCell) {
                    // Formula text is stored without control characters; what needs escaping takes the character path.
                    if (formula.Length <= Utf8TextLimit && formula.AsSpan().IndexOfAny(XmlAttributeSpecialCharacters) < 0
                        && Ascii.IsValid(formula)) {
                        int room = formula.Length + CellBytes;
                        if (_bytes.Length - _position < room) {
                            Commit();
                            Reserve(room);
                        }
                        Append(calculateCell ? "><f ca=\"1\">"u8 : "><f>"u8);
                        Ascii.FromUtf16(formula, _bytes.AsSpan(_position), out int written);
                        _position += written;
                        Append("</f></c>"u8);
                        return;
                    }

                    Commit();
                    WriteFormulaCellValue(_writer, formula, calculateCell);
                    Reserve(CellBytes);
                }

                private void Append(ReadOnlySpan<byte> markup) {
                    markup.CopyTo(_bytes.AsSpan(_position));
                    _position += markup.Length;
                }

                private void Reserve(int count) {
                    _bytes = _writer.ReserveUtf8(count, out _start);
                    _position = _start;
                }

                private void Commit() {
                    _writer.CommitUtf8(_position - _start);
                    _start = _position;
                }
            }

            // Text up to this length is written straight into the UTF-8 buffer; its worst case stays well inside it.
            internal const int Utf8TextLimit = 4096;

            // Printable ASCII but the underscore. Most text passes this one search; it also avoids the generic range search,
            // which boxes until the JIT optimizes it.
            private static readonly SearchValues<char> PlainAscii = SearchValues.Create(
                Utilities.ExcelSanitizer.CharacterRange(' ', '^') + Utilities.ExcelSanitizer.CharacterRange('`', '~'));

            /// <summary>
            /// Whether text needs only the markup escapes. Control characters, surrogate pairs and underscores that may
            /// need x-string escaping take the character path.
            /// </summary>
            internal static bool IsPlainUtf8Text(ReadOnlySpan<char> text) =>
                text.IndexOfAnyExcept(PlainAscii) < 0
                || (text.IndexOfAnyExceptInRange(' ', '\uD7FF') < 0 && text.IndexOf('_') < 0);

            /// <summary>The most bytes <see cref="WriteUtf8InlineText"/> writes: five for a character, as &amp;amp;, plus markup.</summary>
            internal static int GetUtf8InlineTextBytes(int length) => length * 5 + 64;

            /// <summary>Writes text <see cref="IsPlainUtf8Text"/> accepts as an inline string, after the cell's reference and style.</summary>
            [System.Runtime.CompilerServices.MethodImpl(System.Runtime.CompilerServices.MethodImplOptions.AggressiveOptimization)]
            internal static int WriteUtf8InlineText(Span<byte> output, ReadOnlySpan<char> text) {
                if (text.IsEmpty) {
                    " t=\"inlineStr\"><is><t/></is></c>"u8.CopyTo(output);
                    return 32;
                }
                " t=\"inlineStr\"><is><t"u8.CopyTo(output);
                int position = 21;
                if (char.IsWhiteSpace(text[0]) || char.IsWhiteSpace(text[text.Length - 1])) {
                    " xml:space=\"preserve\""u8.CopyTo(output.Slice(position));
                    position += 21;
                }
                output[position++] = (byte)'>';
                while (true) {
                    int special = text.IndexOfAny('&', '<', '>');
                    position += Encoding.UTF8.GetBytes(special < 0 ? text : text.Slice(0, special), output.Slice(position));
                    if (special < 0) break;
                    ReadOnlySpan<byte> entity = text[special] switch {
                        '&' => "&amp;"u8,
                        '<' => "&lt;"u8,
                        _ => "&gt;"u8
                    };
                    entity.CopyTo(output.Slice(position));
                    position += entity.Length;
                    text = text.Slice(special + 1);
                }
                "</t></is></c>"u8.CopyTo(output.Slice(position));
                return position + 13;
            }
        }
    }
}
#endif
