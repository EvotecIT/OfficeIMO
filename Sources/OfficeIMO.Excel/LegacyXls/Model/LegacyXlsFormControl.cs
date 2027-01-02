using System.Text;
using OfficeIMO.Excel.LegacyXls.Biff;
using static OfficeIMO.Excel.LegacyXls.Write.LegacyXlsOfficeArt;

namespace OfficeIMO.Excel.LegacyXls.Model {
    /// <summary>A form control of a worksheet: what it is, what it shows and the cells it uses, as its object record stores it.</summary>
    internal sealed class LegacyXlsFormControl {
        internal const ushort ButtonType = 0x07, CheckBoxType = 0x0B, RadioType = 0x0C, LabelType = 0x0E, SpinType = 0x10, ScrollType = 0x11,
            ListType = 0x12, GroupBoxType = 0x13, DropType = 0x14;
        private const ushort CheckData = 0x0A, RadioData = 0x0B, BarData = 0x0C, Macro = 0x04, Link = 0x0E, CheckValue = 0x12, CheckLink = 0x14,
            RadioRing = 0x11, ListData = 0x13, GroupBoxData = 0x0F;
        private const int MaximumRecordLength = 8224, MaximumEntryLength = 255;
        private const ushort UserInterfaceFlag = 0x0100;

        // The type, its name in VML and in the control's own part, and the name Excel gives a new one.
        private static readonly (ushort Type, string Vml, string Name, string Title)[] Kinds = {
            (ButtonType, "Button", "Button", "Button"), (CheckBoxType, "Checkbox", "CheckBox", "Check Box"), (RadioType, "Radio", "Radio", "Option Button"),
            (LabelType, "Label", "Label", "Label"), (SpinType, "Spin", "Spin", "Spinner"), (ScrollType, "Scroll", "Scroll", "Scroll Bar"),
            (ListType, "List", "List", "List Box"), (GroupBoxType, "GBox", "GBox", "Group Box"), (DropType, "Drop", "Drop", "Drop Down")
        };

        internal LegacyXlsFormControl(ushort type) => Type = type;

        internal ushort Type { get; }
        internal string VmlName => Kinds.First(kind => kind.Type == Type).Vml;
        internal string Name => Kinds.First(kind => kind.Type == Type).Name;
        internal string Title => Kinds.First(kind => kind.Type == Type).Title;
        internal bool HasText => Type is ButtonType or CheckBoxType or RadioType or LabelType or GroupBoxType;
        internal bool IsCheck => Type is CheckBoxType or RadioType;
        internal bool IsList => Type is ListType or DropType;
        internal bool IsBar => Type is SpinType or ScrollType;

        /// <summary>0 for a box without a check mark, 1 for one with it and 2 for one in between.</summary>
        internal int Checked { get; set; }
        internal int Accelerator { get; set; }
        internal bool IsFlat { get; set; }
        internal bool IsFirstRadio { get; set; }
        internal string? LinkedCell { get; set; }
        internal string? ListRange { get; set; }
        internal int Value { get; set; }
        internal int Minimum { get; set; }
        internal int Maximum { get; set; }
        internal int Increment { get; set; } = 1;
        internal int Page { get; set; } = 10;
        internal int BarWidth { get; set; } = 22;
        internal bool IsHorizontal { get; set; }
        internal int Selected { get; set; }
        /// <summary>0 for one entry, 1 for any entries and 2 for ranges of entries.</summary>
        internal int SelectionKind { get; set; }
        internal List<int> SelectedEntries { get; } = new();
        /// <summary>0 for a list, 1 for a list with a field to type in and 2 for a plain list.</summary>
        internal int DropStyle { get; set; }
        internal int DropLines { get; set; } = 8;
        /// <summary>Entries that the control holds itself instead of taking them from cells.</summary>
        internal List<string> Entries { get; } = new();
        internal bool HasMacro { get; private set; }
        /// <summary>Whether a part of the control couldn't be read.</summary>
        internal bool IsIncomplete { get; private set; }

        internal static bool TryGetType(string? vmlName, out ushort type) {
            type = Kinds.FirstOrDefault(kind => string.Equals(kind.Vml, vmlName, StringComparison.OrdinalIgnoreCase)).Type;
            return type != 0;
        }

        internal delegate bool FormulaReader(byte[] parsed, out string? formula);

        /// <summary>Reads the control of an object record, or returns null for another kind of object.</summary>
        internal static LegacyXlsFormControl? TryRead(byte[] record, FormulaReader readFormula) {
            if (record.Length < 22 || BiffRecordReader.ReadUInt16(record, 0) != 0x0015) return null;
            ushort type = BiffRecordReader.ReadUInt16(record, 4);
            if (Kinds.All(kind => kind.Type != type)) return null;
            // Excel draws the arrows of filters, pivot fields and validation lists with such objects of its own.
            if ((BiffRecordReader.ReadUInt16(record, 8) & UserInterfaceFlag) != 0) return null;
            var control = new LegacyXlsFormControl(type);
            for (int offset = 22; offset + 4 <= record.Length;) {
                ushort part = BiffRecordReader.ReadUInt16(record, offset);
                int length = BiffRecordReader.ReadUInt16(record, offset + 2), start = offset + 4;
                if (part == 0) break;
                if (part == ListData && control.IsList) {
                    // The length of the list only says how much fits into the record, and the list is the last part.
                    if (length != 0) control.ReadList(record, start, readFormula);
                    break;
                }
                if (start + length > record.Length) {
                    control.IsIncomplete = true;
                    break;
                }
                control.ReadPart(part, record, start, length, readFormula);
                offset = start + length + (length & 1);
            }
            return control;
        }

        private void ReadPart(ushort part, byte[] record, int start, int length, FormulaReader readFormula) {
            int Number(int offset) => unchecked((short)BiffRecordReader.ReadUInt16(record, start + offset));
            int needed = part switch {
                CheckData when IsCheck => 12,
                CheckValue when IsCheck => 8,
                RadioRing when Type == RadioType => 4,
                GroupBoxData when Type == GroupBoxType => 6,
                BarData => 20,
                _ => 0
            };
            if (length < needed) {
                IsIncomplete = true;
                return;
            }
            switch (part) {
                case CheckData when IsCheck:
                    IsFlat = (Number(10) & 1) != 0;
                    break;
                case CheckValue when IsCheck:
                    Checked = Number(0) is 1 or 2 ? Number(0) : 0;
                    Accelerator = BiffRecordReader.ReadUInt16(record, start + 2);
                    IsFlat = (Number(6) & 1) != 0;
                    break;
                case RadioRing when Type == RadioType:
                    IsFirstRadio = Number(2) != 0;
                    break;
                case GroupBoxData when Type == GroupBoxType:
                    Accelerator = BiffRecordReader.ReadUInt16(record, start);
                    IsFlat = (Number(4) & 1) != 0;
                    break;
                case BarData:
                    (Value, Minimum, Maximum, Increment, Page, BarWidth) = (Number(4), Number(6), Number(8), Number(10), Number(12), Number(16));
                    IsHorizontal = Number(14) != 0;
                    if (IsBar) IsFlat = (Number(18) & 8) != 0;
                    break;
                case Macro:
                    HasMacro = length >= 2 && Number(0) != 0;
                    break;
                case CheckLink when IsCheck:
                case Link when !IsCheck:
                    LinkedCell = ReadFormula(record, start, length, readFormula);
                    break;
            }
        }

        // A formula has its length, four unused bytes and its tokens.
        private string? ReadFormula(byte[] record, int start, int length, FormulaReader readFormula) {
            if (length < 2) return null;
            int size = BiffRecordReader.ReadUInt16(record, start) & 0x7fff;
            if (size == 0) return null;
            if (size + 6 <= length) {
                var parsed = new byte[size + 2];
                WriteAt(parsed, 0, size);
                Buffer.BlockCopy(record, start + 6, parsed, 2, size);
                if (readFormula(parsed, out string? formula)) return formula;
            }
            IsIncomplete = true;
            return null;
        }

        private void ReadList(byte[] record, int start, FormulaReader readFormula) {
            int length = start + 2 > record.Length ? 0 : BiffRecordReader.ReadUInt16(record, start), offset = start + 2 + length;
            if (offset + 8 > record.Length) {
                IsIncomplete = true;
                return;
            }
            ListRange = ReadFormula(record, start + 2, length, readFormula);
            int count = BiffRecordReader.ReadUInt16(record, offset), flags = BiffRecordReader.ReadUInt16(record, offset + 4);
            Selected = BiffRecordReader.ReadUInt16(record, offset + 2);
            IsFlat = (flags & 8) != 0;
            SelectionKind = Math.Min(2, flags >> 4 & 3);
            offset += 8;
            if (Type == DropType) {
                if (offset + 6 > record.Length) {
                    IsIncomplete = true;
                    return;
                }
                DropStyle = Math.Min(2, BiffRecordReader.ReadUInt16(record, offset) & 3);
                DropLines = BiffRecordReader.ReadUInt16(record, offset + 2);
                int textStart = offset += 6;
                if (!TryReadText(record, ref offset, out _)) {
                    IsIncomplete = true;
                    return;
                }
                offset += offset - textStart & 1;
            }
            if ((flags & 2) != 0) {
                for (int index = 0; index < count; index++) {
                    if (!TryReadText(record, ref offset, out string entry)) {
                        IsIncomplete = true;
                        return;
                    }
                    Entries.Add(entry);
                }
            }
            if (SelectionKind == 0) return;
            IsIncomplete |= offset + count > record.Length;
            for (int index = 0; index < count && offset + index < record.Length; index++) {
                if (record[offset + index] != 0) SelectedEntries.Add(index + 1);
            }
        }

        private static bool TryReadText(byte[] record, ref int offset, out string text) {
            text = string.Empty;
            if (offset + 2 > record.Length) return false;
            int count = BiffRecordReader.ReadUInt16(record, offset);
            if (offset + 3 > record.Length) return count == 0;
            bool isWide = (record[offset + 2] & 1) != 0;
            int length = isWide ? count * 2 : count, start = offset + 3;
            if (start + length > record.Length) return false;
            text = isWide ? Encoding.Unicode.GetString(record, start, length) : new string(Enumerable.Range(start, length).Select(index => (char)record[index]).ToArray());
            offset = start + length;
            return true;
        }

        /// <summary>Builds the object record.</summary>
        /// <param name="objectId">The number of the object in its drawing.</param>
        /// <param name="flags">The lock, print and automatic format settings.</param>
        /// <param name="link">The tokens of the linked cell, or none.</param>
        /// <param name="range">The tokens of the cells with the entries, or none.</param>
        /// <param name="nextRadio">For an option button, the number of the next one in its group.</param>
        /// <param name="lostEntries">Whether a list has more or longer entries than its record has room for.</param>
        internal byte[] ToRecord(ushort objectId, ushort flags, byte[] link, byte[] range, ushort nextRadio, out bool lostEntries) {
            lostEntries = false;
            using var stream = new MemoryStream();
            void Write(params int[] values) {
                foreach (int value in values) WriteUInt16(stream, unchecked((ushort)value));
            }
            Write(0x15, 0x12, Type, objectId, flags);
            stream.Write(new byte[12], 0, 12);
            int look = IsFlat ? 3 : 2;
            if (IsCheck) Write(CheckData, 12, Checked, Accelerator, 0, 0, 0, look);
            if (Type == RadioType) Write(RadioData, 6, 0, 0, IsFirstRadio ? 1 : 0);
            if (IsBar || IsList) Write(BarData, 20, 0, 0, Value, Minimum, Maximum, Increment, Page, IsHorizontal ? 1 : 0, BarWidth, Type == DropType ? 0 : IsBar && IsFlat ? 9 : 1);
            if (link.Length != 0) {
                byte[] formula = BuildFormula(link);
                Write(IsCheck ? CheckLink : Link, formula.Length);
                stream.Write(formula, 0, formula.Length);
            }
            if (IsCheck) Write(CheckValue, 8, Checked, Accelerator, 0, look);
            if (Type == RadioType) Write(RadioRing, 4, nextRadio, IsFirstRadio ? 1 : 0);
            if (Type == GroupBoxType) Write(GroupBoxData, 6, Accelerator, 0, IsFlat ? 1 : 0);
            if (!IsList) {
                Write(0, 0);
                return stream.ToArray();
            }

            Write(ListData, MaximumRecordLength - (int)stream.Length - 4);
            byte[] source = range.Length == 0 ? Array.Empty<byte>() : BuildFormula(range);
            Write(source.Length);
            stream.Write(source, 0, source.Length);
            // The entries of the control itself count as far as the record has room for them, and one byte for each says whether it is selected.
            int room = MaximumRecordLength - (int)stream.Length - 24, perEntry = SelectionKind == 0 ? 0 : 1, count = 0;
            List<byte[]> own = source.Length != 0 ? new List<byte[]>() : Entries.Select(static entry => {
                using var text = new MemoryStream();
                string part = entry.Length > MaximumEntryLength ? entry.Substring(0, MaximumEntryLength) : entry;
                WriteUInt16(text, (ushort)part.Length);
                text.WriteByte(1);
                byte[] characters = Encoding.Unicode.GetBytes(part);
                text.Write(characters, 0, characters.Length);
                return text.ToArray();
            }).TakeWhile(entry => (room -= entry.Length + perEntry) >= 0).ToList();
            if (source.Length != 0) {
                int available = CountCells(range);
                count = Math.Min(perEntry == 0 ? ushort.MaxValue : room, available);
                lostEntries = perEntry != 0 && count < available;
            } else {
                count = own.Count;
                lostEntries = count < Entries.Count || Entries.Exists(static entry => entry.Length > MaximumEntryLength);
            }
            Write(count, Math.Min(Selected, count), (own.Count != 0 ? 2 : 0) | (IsFlat ? 8 : 0) | SelectionKind << 4, 0);
            if (Type == DropType) Write(DropStyle, DropLines, 0, 0, 0);
            foreach (byte[] entry in own) stream.Write(entry, 0, entry.Length);
            if (perEntry != 0) {
                var marks = new byte[count];
                foreach (int entry in SelectedEntries.Where(entry => entry >= 1 && entry <= count)) marks[entry - 1] = 1;
                stream.Write(marks, 0, marks.Length);
            }
            if ((stream.Length & 1) != 0) stream.WriteByte(0);
            return stream.ToArray();
        }

        // An area takes its entries from its rows. What a name refers to is only known to Excel, which counts the entries again.
        private int CountCells(byte[] range) => (range[0] & 0x1f, range.Length) switch {
            (0x1b, 11) => Math.Max(1, BiffRecordReader.ReadUInt16(range, 5) - BiffRecordReader.ReadUInt16(range, 3) + 1),
            (0x05, 9) => Math.Max(1, BiffRecordReader.ReadUInt16(range, 3) - BiffRecordReader.ReadUInt16(range, 1) + 1),
            (0x1a or 0x04, _) => 1,
            _ => Math.Max(Selected, SelectedEntries.DefaultIfEmpty().Max())
        };

        private static byte[] BuildFormula(byte[] tokens) {
            var formula = new byte[6 + tokens.Length + (tokens.Length & 1)];
            WriteAt(formula, 0, tokens.Length);
            Buffer.BlockCopy(tokens, 0, formula, 6, tokens.Length);
            return formula;
        }

        private static void WriteAt(byte[] target, int offset, int value) {
            target[offset] = (byte)value;
            target[offset + 1] = (byte)(value >> 8);
        }
    }
}
