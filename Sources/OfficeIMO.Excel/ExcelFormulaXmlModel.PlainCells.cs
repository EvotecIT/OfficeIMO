using System.Text;
using OfficeIMO.Core.Internal.OpenXml;

namespace OfficeIMO.Excel {
    internal sealed partial class ExcelXmlFormulaSheetModel {
        /// <summary>
        /// Reads the next cells of a row while each is written the way spreadsheet writers write it: a canonical reference,
        /// a style and a type, then at most one plain formula and one value. The reader stops in front of the first cell
        /// that has anything else, which it reads with every rule of XML and the format. The cells, formulas and values
        /// have the prefix of their row, and so its namespace.
        /// </summary>
        private void ReadPlainCells(OfficeXmlPullReader reader, string prefix, int rowNumber, ref int previousColumn) {
            if (prefix.Length == 0) {
                ReadPlainCells(reader, default(ExcelUnprefixedCellTags), rowNumber, ref previousColumn);
                return;
            }
            if (_prefixedTags.Prefix != prefix) _prefixedTags = new ExcelPrefixedCellTags(prefix);
            ReadPlainCells(reader, _prefixedTags, rowNumber, ref previousColumn);
        }

        private ExcelPrefixedCellTags _prefixedTags;

        private void ReadPlainCells<TTags>(OfficeXmlPullReader reader, TTags tags, int rowNumber, ref int previousColumn) where TTags : struct, IExcelCellTags {
            ReadOnlySpan<byte> xml = reader.Remaining;
            int read = 0;
            while (TryReadPlainCell(xml, tags, ref read, rowNumber, previousColumn, out int column)) previousColumn = column;
            if (read > 0) reader.SkipElements(read);
        }

        private bool TryReadPlainCell<TTags>(ReadOnlySpan<byte> xml, TTags tags, ref int read, int rowNumber, int previousColumn, out int column)
            where TTags : struct, IExcelCellTags {
            column = 0;
            int position = read;
            if (!xml.Slice(position).StartsWith(tags.CellOpen)) return false;
            int start = position += 6 + tags.PrefixLength;
            int character;
            while ((uint)(character = At(xml, position) - 'A') <= 25U) {
                column = column * 26 + character + 1;
                if (++position - start > 3) return false;
            }
            if (column <= previousColumn || column > ExcelA1.MaxColumns || At(xml, position) == '0') return false;
            int row = 0;
            start = position;
            while ((uint)(character = At(xml, position) - '0') <= 9U) {
                row = row * 10 + character;
                if (++position - start > 7) return false;
            }
            if (row != rowNumber || At(xml, position++) != '"') return false;

            var cell = new ExcelXmlFormulaCellData(column);
            bool hasStyle = false, hasType = false;
            while (At(xml, position) == ' ') {
                int name = At(xml, position + 1);
                if (At(xml, position + 2) != '=' || At(xml, position + 3) != '"') return false;
                start = position += 4;
                if (name == 's' && !hasStyle) {
                    hasStyle = true;
                    uint style = 0U;
                    while ((uint)(character = At(xml, position) - '0') <= 9U) {
                        style = style * 10U + (uint)character;
                        if (++position - start > 9) return false;
                    }
                    if (position == start) return false;
                    cell.Style = style;
                } else if (name == 't' && !hasType) {
                    hasType = true;
                    switch (At(xml, position++)) {
                        case 'n': cell.Type = ExcelCellValueType.Number; break;
                        case 'b': cell.Type = ExcelCellValueType.Boolean; break;
                        case 'e': cell.Type = ExcelCellValueType.Error; break;
                        case 's':
                            cell.Type = ExcelCellValueType.SharedString;
                            if (At(xml, position) == 't' && At(xml, position + 1) == 'r') {
                                cell.Type = ExcelCellValueType.String;
                                position += 2;
                            }
                            break;
                        default: return false;
                    }
                } else {
                    return false;
                }
                if (At(xml, position++) != '"') return false;
            }

            string? formula = null;
            if (At(xml, position) == '/' && At(xml, position + 1) == '>') {
                position += 2;
            } else {
                if (At(xml, position++) != '>') return false;
                if (xml.Slice(position).StartsWith(tags.FormulaOpen)) {
                    position += 3 + tags.PrefixLength;
                    if (!TryReadFormulaText(xml, ref position, out formula) || !xml.Slice(position).StartsWith(tags.FormulaClose)) return false;
                    position += 4 + tags.PrefixLength;
                }
                if (xml.Slice(position).StartsWith(tags.ValueOpen)) {
                    position += 3 + tags.PrefixLength;
                    if (ExcelCanonicalNumber.TryReadPrefix(xml, position, out double number, out int end) && At(xml, end) == '<') {
                        cell.SetNumber(number);
                        position = end;
                    } else if (TryReadPlainText(xml, ref position, out string text)) {
                        cell.Value = text;
                    } else {
                        return false;
                    }
                    if (!xml.Slice(position).StartsWith(tags.ValueClose)) return false;
                    position += 4 + tags.PrefixLength;
                }
                if (!xml.Slice(position).StartsWith(tags.CellClose)) return false;
                position += 4 + tags.PrefixLength;
            }

            int index = AddCell(cell);
            if (formula != null) {
                ExcelXmlFormulaCellRecord.Details details = Handle(index, rowNumber).More;
                details.Formula = true;
                details.FormulaText = formula;
                _formulas.Add(index);
            }
            read = position;
            return true;
        }

        /// <summary>Reads printable ASCII up to the next tag; text with references or other characters is left to the XML reader.</summary>
        private static bool TryReadPlainText(ReadOnlySpan<byte> xml, ref int position, out string text) {
            text = string.Empty;
            int end = position;
            while (At(xml, end) is >= 0x20 and < 0x7F and not '<' and not '&') end++;
            if (At(xml, end) != '<') return false;
            if (end > position) {
#if NET8_0_OR_GREATER
                text = Encoding.ASCII.GetString(xml.Slice(position, end - position));
#else
                text = Encoding.ASCII.GetString(xml.Slice(position, end - position).ToArray());
#endif
            }
            position = end;
            return true;
        }

        /// <summary>Reads formula text, in which comparison and concatenation operators and quotes may be written as references.</summary>
        private static bool TryReadFormulaText(ReadOnlySpan<byte> xml, ref int position, out string text) {
            if (TryReadPlainText(xml, ref position, out text)) return true;
            Span<char> buffer = stackalloc char[256];
            int length = 0, read = position;
            for (int value = At(xml, read); value != '<'; value = At(xml, read)) {
                if (length == buffer.Length || value is < 0x20 or >= 0x7F) return false;
                read++;
                if (value == '&') {
                    ReadOnlySpan<byte> name = xml.Slice(read);
                    if (name.StartsWith("gt;"u8)) { value = '>'; read += 3; }
                    else if (name.StartsWith("lt;"u8)) { value = '<'; read += 3; }
                    else if (name.StartsWith("amp;"u8)) { value = '&'; read += 4; }
                    else if (name.StartsWith("quot;"u8)) { value = '"'; read += 5; }
                    else if (name.StartsWith("apos;"u8)) { value = '\''; read += 5; }
                    else return false;
                }
                buffer[length++] = (char)value;
            }
            text = buffer.Slice(0, length).ToString();
            position = read;
            return true;
        }

        private static bool TryReadRowNumber(OfficeXmlPullReader reader, out int row) {
            row = 0;
            for (int index = 0; index < reader.AttributeCount; index++) {
                if (reader.GetAttributeNamespace(index, out _) != OfficeXmlNamespaces.None || reader.GetAttributeLocalName(index) != "r") continue;
                reader.GetAttributeRawValue(index, out int start, out int length);
                if (!TryParseUInt(reader, index, start, length, out uint number) || number == 0U || number > ExcelA1.MaxRows) return false;
                row = (int)number;
                return true;
            }
            return false;
        }

        // Past the end reads as zero, which no markup character is.
        [System.Runtime.CompilerServices.MethodImpl(System.Runtime.CompilerServices.MethodImplOptions.AggressiveInlining)]
        private static int At(ReadOnlySpan<byte> xml, int position) => (uint)position < (uint)xml.Length ? xml[position] : 0;
    }
}
