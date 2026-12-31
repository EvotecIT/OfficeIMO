using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.LegacyXls.Write;
using OfficeIMO.Excel.Utilities;
using OfficeIMO.Excel.Xlsb.Projection;
using OfficeIMO.Excel.Xlsb.Write;

namespace OfficeIMO.Excel.Xlsb.Biff12 {
    /// <summary>
    /// The formula of a calculated field or item (PivotParsedFormula, MS-XLSB 2.5.98.15). In the text it names fields, as in
    /// Sales/Units, or items, as in Product[Tea]*2. The tokens count those names, whose fields and items follow the formula (PNAMES).
    /// </summary>
    internal sealed class XlsbPivotFormula {
        private const int BrtBeginPNames = 253, BrtEndPNames = 254, BrtBeginPName = 255, BrtEndPName = 256, BrtBeginPNPairs = 257, BrtEndPNPairs = 258, BrtBeginPNPair = 259, BrtEndPNPair = 260;
        private const int Spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
        private const int NoItem = -1;

        private readonly OfficeXmlNode _owner;
        private readonly Fields _fields;
        private readonly bool _namesItems;
        private readonly List<(int Field, int Item)> _names = new();
        private byte[] _tokens = Array.Empty<byte>();

        private XlsbPivotFormula(OfficeXmlNode owner, Fields fields) {
            _owner = owner;
            _fields = fields;
            _namesItems = owner.LocalName == "calculatedItem";
        }

        /// <summary>Writes the formula of <paramref name="fields"/> and returns it for <see cref="WriteNames"/>.</summary>
        internal static XlsbPivotFormula Write(XlsbRecordFields fields, Fields cache) {
            string text = ExcelSanitizer.DecodeXString(fields.Attribute("formula") ?? throw fields.Unsupported("formula"));
            var formula = new XlsbPivotFormula(fields.Element, cache);
            if (!XlsbFormulaEncoder.TryEncode(text, LegacyXlsFormulaNameIndex.Empty, -1, null, out byte[] payload, out string? reason,
                resultClass: ExcelNativeFormulaOperandTypes.Value, pivotNames: formula.TryAddName)) {
                throw new NotSupportedException($"Native XLSB generation cannot encode the formula '{text}' of a {fields.Element.LocalName} element: {reason}");
            }
            fields.WriteBytes(payload.Skip(2).ToArray()); // without the flags of a cell
            return formula;
        }

        /// <summary>Reads the tokens of a formula. Its text needs the names behind it and all fields: see <see cref="ReadNames"/> and <see cref="Finish"/>.</summary>
        internal static XlsbPivotFormula Read(XlsbRecordFields fields, Fields cache) {
            var formula = new XlsbPivotFormula(fields.Element, cache) { _tokens = fields.ReadBytes(fields.ReadUnsigned(4)) };
            if (fields.ReadUnsigned(4) != 0U) throw formula.Damaged();
            return formula;
        }

        internal void WriteNames(XlsbRecordTree tree) {
            if (_names.Count == 0) return;
            tree.Write(BrtBeginPNames, BitConverter.GetBytes(_names.Count));
            foreach ((int field, int item) in _names) {
                using var name = new MemoryStream();
                XlsbPayloadWriter.WriteUInt32(name, _namesItems ? uint.MaxValue : (uint)field);
                XlsbPayloadWriter.WriteUInt16(name, 1); // no function of its own, as Excel writes it
                tree.Write(BrtBeginPName, name.ToArray());
                if (_namesItems) {
                    using var pair = new MemoryStream();
                    pair.WriteByte(0); // the position of the item in the cache
                    XlsbPayloadWriter.WriteUInt32(pair, (uint)field);
                    XlsbPayloadWriter.WriteUInt32(pair, (uint)item);
                    tree.Write(BrtBeginPNPairs, BitConverter.GetBytes(1));
                    tree.Write(BrtBeginPNPair, pair.ToArray());
                    tree.Write(BrtEndPNPair, Array.Empty<byte>());
                    tree.Write(BrtEndPNPairs, Array.Empty<byte>());
                }
                tree.Write(BrtEndPName, Array.Empty<byte>());
            }
            tree.Write(BrtEndPNames, Array.Empty<byte>());
        }

        internal void ReadNames(XlsbRecordTree tree) {
            if (tree.NextType != BrtBeginPNames) return;
            tree.Take();
            while (tree.NextType == BrtBeginPName) {
                var name = new XlsbBinaryCursor(tree.Take().Data);
                int field = name.ReadInt32(), item = NoItem;
                name.ReadByte();
                if ((name.ReadByte() & 1) != 0) throw Damaged(); // a field that no longer exists
                if (_namesItems) {
                    Expect(tree, BrtBeginPNPairs);
                    var pair = new XlsbBinaryCursor(Expect(tree, BrtBeginPNPair));
                    if (pair.ReadByte() != 0) throw Damaged(); // an item by its place in the report, such as Month[-1]
                    field = pair.ReadInt32();
                    item = pair.ReadInt32();
                    if (item < 0) throw Damaged();
                    Expect(tree, BrtEndPNPair);
                    Expect(tree, BrtEndPNPairs);
                }
                Expect(tree, BrtEndPName);
                _names.Add((field, item));
            }
            Expect(tree, BrtEndPNames);
        }

        /// <summary>Gives the element the text of the formula, once every field is known.</summary>
        internal void Finish() {
            if (!XlsbFormulaTextReader.TryRead(_tokens, out string? text, pivotName: NameText)) throw Damaged();
            _owner.SetAttribute("formula", ExcelSanitizer.EncodeAttributeXString(text!));
        }

        private byte[] Expect(XlsbRecordTree tree, int type) => tree.Take() is { } record && record.Type == type ? record.Data : throw Damaged();

        private InvalidDataException Damaged() => new($"The formula of a {_owner.LocalName} element can't be shown.");

        private string? NameText(uint index) {
            if (index >= _names.Count) return null;
            (int field, int item) = _names[(int)index];
            if (_fields.Name(field) is not { Length: > 0 } name) return null;
            if (item == NoItem) return Quote(name);
            return _fields.ItemName(field, item) is string text ? Quote(name) + "[" + Quote(text) + "]" : null;
        }

        /// <summary>Reads the field or item named at <paramref name="position"/> and returns the length of its name, or 0, and its number in the formula.</summary>
        private int TryAddName(string text, int position, out uint index) {
            index = 0;
            int end = position;
            if (!TryReadPart(text, ref end, inBrackets: false, out string first, out bool isQuoted)) return 0;
            if (!isQuoted && (Same(first, "TRUE") || Same(first, "FALSE")) && (end == text.Length || text[end] != '[')) return 0;
            (int Field, int Item) name = (-1, NoItem);
            if (end < text.Length && text[end] == '[') {
                end++;
                if (!_namesItems || !TryReadPart(text, ref end, inBrackets: true, out string itemName, out bool quoted) || end == text.Length || text[end++] != ']') return 0;
                // Without quotes, a number is the place of an item in the report.
                if (!quoted && itemName.TrimStart('+', '-').All(char.IsDigit)) return 0;
                name.Field = _fields.Find(first);
                name.Item = _fields.FindItem(name.Field, itemName);
            } else if (_namesItems) {
                // An item of the field that the calculated item belongs to.
                foreach (OfficeXmlNode reference in _owner.Child(Spreadsheet, "pivotArea").Child(Spreadsheet, "references").Children(Spreadsheet, "reference")) {
                    if (name.Item >= 0 || reference.UInt32Attribute("field") is not uint own || own > int.MaxValue) continue;
                    name = ((int)own, _fields.FindItem((int)own, first));
                }
            } else {
                name.Field = _fields.Find(first);
            }
            if (name.Field < 0 || _namesItems && name.Item < 0) return 0;
            int known = _names.IndexOf(name);
            if (known < 0) {
                known = _names.Count;
                _names.Add(name);
            }
            index = (uint)known;
            return end - position;
        }

        private static bool TryReadPart(string text, ref int position, bool inBrackets, out string part, out bool quoted) {
            var builder = new StringBuilder();
            quoted = position < text.Length && text[position] == '\'';
            if (quoted) {
                for (position++; position < text.Length; position++) {
                    if (text[position] == '\'' && (++position == text.Length || text[position] != '\'')) {
                        part = builder.ToString();
                        return part.Length != 0;
                    }
                    builder.Append(text[position]);
                }
                part = string.Empty;
                return false;
            }
            int start = position;
            if (inBrackets) while (position < text.Length && text[position] != ']') position++;
            else if (position < text.Length && !char.IsDigit(text[position]) && text[position] != '.') while (position < text.Length && IsNamePart(text[position])) position++;
            part = text.Substring(start, position - start);
            return part.Length != 0;
        }

        private static bool IsNamePart(char character) => char.IsLetterOrDigit(character) || character is '_' or '.' or '?' or '\\';

        private static bool Same(string left, string right) => string.Equals(left, right, StringComparison.OrdinalIgnoreCase);

        private static string Quote(string name) {
            bool plain = (char.IsLetter(name[0]) || name[0] == '_') && name.All(IsNamePart) && !Same(name, "TRUE") && !Same(name, "FALSE");
            return plain ? name : "'" + name.Replace("'", "''") + "'";
        }

        /// <summary>The names of the fields and items of a cache, looked up once all of them are known.</summary>
        internal sealed class Fields {
            private readonly Lazy<(List<OfficeXmlNode> Nodes, Dictionary<string, int> Positions)> _fields;
            private readonly Dictionary<int, (string?[] Names, Dictionary<string, int> Positions)> _items = new();

            internal Fields(OfficeXmlNode definition) => _fields = new(() => {
                List<OfficeXmlNode> nodes = definition.Child(Spreadsheet, "cacheFields").Children(Spreadsheet, "cacheField").ToList();
                return (nodes, Index(nodes.Select(static field => Name(field)).ToArray()));
            });

            internal string? Name(int field) => field >= 0 && field < _fields.Value.Nodes.Count ? Name(_fields.Value.Nodes[field]) : null;

            private static string? Name(OfficeXmlNode field) => field.Attribute("name") is string name ? ExcelSanitizer.DecodeXString(name) : null;

            internal int Find(string name) => _fields.Value.Positions.TryGetValue(name, out int field) ? field : -1;

            internal string? ItemName(int field, int item) => Items(field).Names is { } names && item >= 0 && item < names.Length ? names[item] : null;

            internal int FindItem(int field, string name) => Items(field).Positions.TryGetValue(name, out int item) ? item : NoItem;

            /// <summary>The items of a field, without a name when it depends on a number format. A grouped field has none here.</summary>
            private (string?[] Names, Dictionary<string, int> Positions) Items(int field) {
                if (_items.TryGetValue(field, out var items)) return items;
                string?[] names = Name(field) == null || _fields.Value.Nodes[field].Child(Spreadsheet, "fieldGroup").Exists ? Array.Empty<string?>()
                    : _fields.Value.Nodes[field].Child(Spreadsheet, "sharedItems").Children().ToList().Select(static item => item.LocalName switch {
                        "s" when item.Attribute("v") is { Length: > 0 } text => ExcelSanitizer.DecodeXString(text),
                        "n" => item.Attribute("v"),
                        "b" => item.BooleanAttribute("v") == true ? "TRUE" : "FALSE",
                        _ => null
                    }).ToArray();
                return _items[field] = (names, Index(names));
            }

            private static Dictionary<string, int> Index(string?[] names) {
                var positions = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
                for (int index = 0; index < names.Length; index++) {
                    // A text and a number can look the same, and a formula can't tell which of them it means.
                    if (names[index] is string name) positions[name] = positions.ContainsKey(name) ? NoItem : index;
                }
                return positions;
            }
        }
    }
}
