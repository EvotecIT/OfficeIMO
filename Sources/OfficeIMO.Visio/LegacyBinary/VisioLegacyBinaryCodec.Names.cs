using System.Globalization;
using System.Xml.Linq;

namespace OfficeIMO.Visio {
    internal sealed partial class VisioLegacyBinaryCodec {
        private const uint UserCellList = 0x67, ShapeDataList = 0x6d, NameTable = 0x32, NameList = 0xc9;
        private readonly Dictionary<uint, string> _names = new();

        /// <summary>
        /// The names of the drawing, which name lists refer to by number. Objects and rows can share a name or a text,
        /// so its characters count where it is written.
        /// </summary>
        private void ReadNames(VisioBinaryContainer.Node table) {
            // Entries can point at the same bytes; they share one string.
            var read = new Dictionary<byte[], string>();
            foreach (var entry in table.Children.Where(child => child.Type == 0x33)) {
                _token.ThrowIfCancellationRequested();
                // The number of uses comes first. Unused entries end there, and a name can fill its record without a zero character.
                if (!read.TryGetValue(entry.Data, out string? name)) {
                    int start = entry.Shift + 4, end = start;
                    while (end < entry.Data.Length - 1 && VisioBinaryData.U16(entry.Data, end) != 0) end += 2;
                    read.Add(entry.Data, name = end > start ? VisioBinaryData.Unicode(entry.Data, start, end - start) : string.Empty);
                }
                if (name.Length > 0) _names[entry.Id] = name;
            }
        }

        private string ReadName(VisioBinaryContainer.Node node, int relativeOffset) {
            int offset = node.Shift + relativeOffset;
            VisioBinaryData.Require(node.Data, offset, 2);
            int end = offset;
            while (end < node.Data.Length - 1 && VisioBinaryData.U16(node.Data, end) != 0) end += 2;
            if (end >= node.Data.Length - 1) throw new InvalidDataException("Binary Visio name is unterminated.");
            return Text(VisioBinaryData.Unicode(node.Data, offset, end - offset));
        }

        private static VisioBinaryChunks.Chunk Whole(VisioBinaryContainer.Node node) =>
            new(node.Type, node.Id, 0, node.Data, node.Shift, node.Data.Length - node.Shift);

        /// <summary>The names of the masters or pages below a node.</summary>
        private Dictionary<uint, (string Local, string Universal)> ReadNameList(VisioBinaryContainer.Node parent) {
            var result = new Dictionary<uint, (string, string)>();
            foreach (var list in parent.Children.Where(child => child.Type == NameList)) ReadNameList(Whole(list), result);
            return result;
        }

        private void ReadNameList(VisioBinaryChunks.Chunk list, Dictionary<uint, (string Local, string Universal)> result) {
            if (list.Length < 4) return;
            // Every entry has 13 bytes: the local name, the universal name, the object they belong to and flags.
            int count = (int)Math.Min(list.U32(0), (list.Length - 4) / 13);
            _container.CountRecords(count);
            for (int index = 0; index < count; index++) {
                int offset = 4 + index * 13;
                if ((index & 255) == 0) _token.ThrowIfCancellationRequested();
                bool local = _names.TryGetValue(list.U32(offset), out string? name), universal = _names.TryGetValue(list.U32(offset + 4), out string? nameU);
                if (string.IsNullOrEmpty(name) && string.IsNullOrEmpty(nameU)) continue;
                result[list.U32(offset + 8)] = (local && name!.Length > 0 ? name : nameU!, universal && nameU!.Length > 0 ? nameU : name!);
            }
        }

        /// <summary>The names of the shapes directly on a page or in a group, given the records of its sheet.</summary>
        private Dictionary<uint, (string Local, string Universal)> MemberNames(List<VisioBinaryChunks.Chunk> chunks) {
            var result = new Dictionary<uint, (string, string)>();
            int header = chunks.FindIndex(chunk => chunk.Type is 0x46 or 0x47);
            if (header >= 0) foreach (var list in chunks.Skip(header + 1).Where(chunk => chunk.Type == NameList && chunk.Level == chunks[header].Level + 1)) ReadNameList(list, result);
            return result;
        }

        private void Name(XElement element, Dictionary<uint, (string Local, string Universal)> names, uint id, string? fallback = null) {
            if (names.TryGetValue(id, out var name)) { element.SetAttributeValue("Name", Text(name.Local)); element.SetAttributeValue("NameU", Text(name.Universal)); }
            else if (fallback != null) { element.SetAttributeValue("Name", fallback); element.SetAttributeValue("NameU", fallback); }
        }

        /// <summary>A row of shape data. Cells that are the master's are left out.</summary>
        private XElement ReadShapeData(VisioBinaryChunks.Chunk row, Dictionary<uint, (string Local, string Universal)> names, Dictionary<uint, string> strings) {
            var result = new XElement(Ns + "Prop", Id(row.Id));
            Name(result, names, row.Id);
            int type = row.Byte(25);
            // A field without a value has a zero without a unit.
            Dictionary<byte, string> literals = ReadLiterals(row, 36, out bool hasValue);
            if (CachedValue(row, literals, strings, type) is string value && (hasValue || row.Byte(0) != NoUnit || row.Number(1) != 0D)) result.Add(Cell("Value", Text(value)));
            foreach (var cell in new[] { (1, "Prompt"), (2, "Label"), (3, "Format"), (4, "SortKey") })
                // A cell with a calculated text has the number of its last result.
                if (literals.TryGetValue((byte)cell.Item1, out string? text) || strings.TryGetValue(row.U32(5 + cell.Item1 * 4), out text))
                    result.Add(Cell(cell.Item2, Text(text.TrimEnd('\0'))));
            result.Add(Cell("Type", type), Cell("Invisible", row.Byte(27) == 0 ? 0 : 1), Cell("LangID", row.Byte(28) | row.Byte(29) << 8));
            return result;
        }

        private XElement? ReadUserCell(VisioBinaryChunks.Chunk row, Dictionary<uint, (string Local, string Universal)> names, Dictionary<uint, string> strings) {
            if (!names.ContainsKey(row.Id) || CachedValue(row, ReadLiterals(row, 15, out _), strings, type: 2) is not string value) return null;
            var result = new XElement(Ns + "User", Id(row.Id));
            Name(result, names, row.Id);
            result.Add(Cell("Value", Text(value)));
            return result;
        }

        private const byte TextUnit = 0xe8, NoUnit = 0x20;
        // What a row has in place of the number of its text.
        private const uint Inherited = 0xfffffffe, InFormula = 0xfffffffd, NoText = 0xfffffffc;

        private static string? CachedValue(VisioBinaryChunks.Chunk row, Dictionary<byte, string> literals, Dictionary<uint, string> strings, int type) {
            if (row.Byte(0) == TextUnit) return row.U32(1) switch {
                Inherited => null,
                InFormula => literals.TryGetValue(0, out string? literal) ? literal : null,
                NoText => string.Empty,
                uint index => strings.TryGetValue(index, out string? text) ? text.TrimEnd('\0') : null
            };
            // Other references, such as to a number with a compound unit.
            if (row.Byte(0) > TextUnit) return null;
            double number = row.Number(1);
            if (double.IsNaN(number) || double.IsInfinity(number)) return null;
            // Dates are days since the end of 1899.
            if (type == 5 && number > 0D && number < 2958466D) return DateTime.FromOADate(number).ToString("yyyy-MM-ddTHH:mm:ss", CultureInfo.InvariantCulture);
            return OfficeIMO.Core.Internal.OfficeRoundTripText.Format(number, CultureInfo.InvariantCulture);
        }

        /// <summary>
        /// Reads the formulas after the fixed part of a row that are plain text. Each has its length, a marker, the number of its cell
        /// and tokens; a text token has a character count, ends with a zero character
        /// and doubles its quotes, as in a written formula.
        /// </summary>
        private static Dictionary<byte, string> ReadLiterals(VisioBinaryChunks.Chunk row, int offset, out bool hasValue) {
            var result = new Dictionary<byte, string>();
            hasValue = false;
            while (offset + 6 <= row.Length) {
                uint length = row.U32(offset);
                if (length < 6 || length > row.Length - offset) break;
                byte cell = row.Byte(offset + 5);
                hasValue |= cell == 0;
                if (length >= 11 && row.Byte(offset + 6) == 0x60 && row.Byte(offset + 7) * 2 + 11 == length && !result.ContainsKey(cell))
                    result.Add(cell, VisioBinaryData.Unicode(row.Data, row.Offset + offset + 8, row.Byte(offset + 7) * 2).Replace("\"\"", "\""));
                offset += (int)length;
            }
            return result;
        }
    }
}
