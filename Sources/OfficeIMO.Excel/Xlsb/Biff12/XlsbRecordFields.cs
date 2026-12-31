using System.Globalization;
using System.Xml;
using OfficeIMO.Core.Internal;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.Utilities;
using OfficeIMO.Excel.Xlsb.Model;
using OfficeIMO.Excel.Xlsb.Write;

namespace OfficeIMO.Excel.Xlsb.Biff12 {
    /// <summary>
    /// The payload of one record and the element that holds the same settings. A record's layout is stated once, as calls in
    /// payload order, and runs in both directions: it fills the element from the payload, or the payload from the element.
    /// </summary>
    internal sealed class XlsbRecordFields {
        private const int MaximumText = 32_767;
        private const string RelationshipPrefix = "r:";
        private readonly XlsbBinaryCursor? _input;
        private readonly XlsbImportOptions? _options;
        private readonly MemoryStream _output = new MemoryStream();
        private readonly HashSet<string> _known = new HashSet<string>(StringComparer.Ordinal);
        private readonly HashSet<string> _present = new HashSet<string>(StringComparer.Ordinal);
        private uint _bits;
        private int _bitCount;

        /// <summary>Encodes <paramref name="element"/>.</summary>
        internal XlsbRecordFields(OfficeXmlNode element) => Element = element;

        /// <summary>Decodes <paramref name="payload"/> into <paramref name="element"/>.</summary>
        internal XlsbRecordFields(OfficeXmlNode element, byte[] payload, XlsbImportOptions options) : this(element) {
            _input = new XlsbBinaryCursor(payload);
            _options = options;
        }

        internal OfficeXmlNode Element { get; }

        internal bool Reading => _input != null;

        /// <summary>The bytes that are still to be decoded.</summary>
        internal int Remaining => _input?.Remaining ?? 0;

        /// <summary>A flag that equals a boolean attribute.</summary>
        internal void Flag(string name, bool omitted) => Flag(name, omitted, inverted: false);

        /// <summary>A flag that is set while a boolean attribute is false.</summary>
        internal void NotFlag(string name, bool omitted) => Flag(name, omitted, inverted: true);

        private void Flag(string name, bool omitted, bool inverted) {
            if (Reading) {
                bool value = ReadBits(1) != 0 ^ inverted;
                if (value != omitted) Element.SetAttribute(name, value ? "1" : "0");
            } else {
                WriteBits((ReadBoolean(name) ?? omitted) ^ inverted ? 1U : 0U, 1);
            }
        }

        /// <summary>A flag that says whether the text attribute <paramref name="name"/> follows in the payload.</summary>
        internal bool HasFlag(string name, bool inverted = false) {
            bool present = Reading ? ReadBits(1) != 0 ^ inverted : Attribute(name) != null;
            if (present) _present.Add(name);
            if (!Reading) WriteBits(present ^ inverted ? 1U : 0U, 1);
            return present;
        }

        /// <summary>Bits without a meaning, or one the element has no place for.</summary>
        internal void Unused(int width, uint value = 0U) {
            if (Reading) ReadBits(width);
            else WriteBits(value, width);
        }

        /// <summary>Bits for something the element can't hold. Reading a set one fails.</summary>
        internal void Refuse(int width, string meaning) {
            if (Reading ? ReadBits(width) != 0U : false) throw Damaged(meaning);
            if (!Reading) WriteBits(0U, width);
        }

        /// <summary>Bytes without a meaning.</summary>
        internal void Padding(int size) {
            if (Reading) ReadUnsigned(size);
            else WriteUnsigned(0U, size);
        }

        /// <summary>A number of <paramref name="width"/> bits.</summary>
        internal void BitNumber(string name, int width, uint omitted) {
            if (Reading) {
                uint value = ReadBits(width);
                if (value != omitted) Element.SetUInt32Attribute(name, value);
                return;
            }
            uint stored = Parse(name, static text => XmlConvert.ToUInt32(text)) ?? omitted;
            if (stored >= 1U << width) throw Unsupported(name);
            WriteBits(stored, width);
        }

        /// <summary>A boolean attribute stored as one of two codes.</summary>
        internal void BooleanCode(string name, int width, bool omitted, uint whenFalse, uint whenTrue) {
            if (Reading) {
                uint code = ReadBits(width);
                if (code != whenFalse && code != whenTrue) throw Damaged(name);
                if ((code == whenTrue) != omitted) Element.SetAttribute(name, code == whenTrue ? "1" : "0");
            } else {
                WriteBits(ReadBoolean(name) ?? omitted ? whenTrue : whenFalse, width);
            }
        }

        /// <summary>Bits that stand for the values of a token attribute. The first value is the one to assume without the attribute.</summary>
        internal void BitChoice(string name, int width, params (string? Token, uint Code)[] values) {
            if (Reading) {
                uint code = ReadBits(width);
                int index = Array.FindIndex(values, value => value.Code == code);
                if (index < 0) throw Damaged(name);
                if (values[index].Token != values[0].Token) Element.SetAttribute(name, values[index].Token);
                return;
            }
            string? token = Attribute(name);
            int match = token == null ? 0 : Array.FindIndex(values, value => value.Token == token);
            if (match < 0) throw Unsupported(name);
            WriteBits(values[match].Code, width);
        }

        /// <summary>A little-endian integer of <paramref name="size"/> bytes.</summary>
        /// <param name="name">The attribute.</param>
        /// <param name="size">1, 2 or 4 bytes.</param>
        /// <param name="omitted">The value without the attribute, or null when the attribute is required.</param>
        /// <param name="signed">Whether the attribute is written as a signed number.</param>
        /// <param name="always">Whether reading states the attribute even when it has the omitted value.</param>
        internal void Number(string name, int size, long? omitted = null, bool signed = false, bool always = false) {
            if (Reading) {
                uint raw = ReadUnsigned(size);
                long value = !signed ? raw : size == 2 ? unchecked((short)raw) : unchecked((int)raw);
                if (value != omitted || always) Element.SetAttribute(name, value.ToString(CultureInfo.InvariantCulture));
                return;
            }
            long stored = Parse(name, static text => XmlConvert.ToInt64(text)) ?? omitted ?? throw Missing(name);
            long range = 1L << size * 8;
            if (signed ? stored < -range / 2 || stored >= range / 2 : stored < 0 || stored >= range) throw Unsupported(name);
            WriteUnsigned(unchecked((uint)stored), size);
        }

        /// <summary>An index into the values of a token attribute, stored in <paramref name="size"/> bytes.</summary>
        internal void Choice(string name, int size, string[] tokens, string omitted, uint firstCode = 0U) {
            if (Reading) {
                uint code = ReadUnsigned(size) - firstCode;
                if (code >= tokens.Length) throw Damaged(name);
                if (tokens[code] != omitted) Element.SetAttribute(name, tokens[code]);
                return;
            }
            int index = Array.IndexOf(tokens, Attribute(name) ?? omitted);
            if (index < 0) throw Unsupported(name);
            WriteUnsigned((uint)index + firstCode, size);
        }

        internal void Double(string name, double omitted) {
            if (Reading) {
                double value = ReadDouble();
                if (value != omitted) Element.SetAttribute(name, InvariantNumberText.Get(value));
            } else {
                WriteDouble(ParseDouble(name) ?? omitted);
            }
        }

        /// <summary>The text announced by <see cref="HasFlag"/>, if there is any.</summary>
        internal void Text(string name) {
            if (_present.Contains(name)) RequiredText(name);
        }

        internal void RequiredText(string name) {
            if (Reading) {
                SetText(name, ReadText());
                return;
            }
            string value = Attribute(name) ?? throw Missing(name);
            WriteText(ExcelSanitizer.DecodeXString(value));
        }

        internal void OptionalText(string name) {
            if (Reading) {
                Align();
                if (XlsbBinaryValueReader.ReadNullableWideString(_input!, MaximumText, _options!) is string text) SetText(name, text);
            } else {
                Align();
                if (Attribute(name) is string value) WriteText(ExcelSanitizer.DecodeXString(value));
                else XlsbPayloadWriter.WriteNullableWideString(_output, null);
            }
        }

        /// <summary>A cell range, as first row, last row, first column and last column. Returns its first cell, counted from zero.</summary>
        internal (int FirstRow, int FirstColumn) Range(string name) {
            if (Reading) {
                int[] edges = new int[4];
                for (int index = 0; index < edges.Length; index++) {
                    uint edge = ReadUnsigned(4);
                    if (edge >= (index < 2 ? 1_048_576U : 16_384U)) throw Damaged(name);
                    edges[index] = (int)edge + 1;
                }
                Element.SetAttribute(name, new XlsbCellRange(edges[0], edges[1], edges[2], edges[3]).ToA1Reference());
                return (edges[0] - 1, edges[2] - 1);
            }
            if (!XlsbPayloadWriter.TryParseRange(Attribute(name) ?? throw Missing(name), out int firstRow, out int firstColumn, out int lastRow, out int lastColumn)) throw Unsupported(name);
            Align();
            XlsbPayloadWriter.WriteRfX(_output, firstRow, firstColumn, lastRow, lastColumn);
            return (firstRow - 1, firstColumn - 1);
        }

        /// <summary>An attribute that says nothing about content of the supported kind, or that is stored elsewhere.</summary>
        internal void Ignore(params string[] names) => _known.UnionWith(names);

        #region Raw values

        /// <summary>An attribute, or a relationship id for a name such as <c>r:id</c>.</summary>
        internal string? Attribute(string name) {
            _known.Add(name);
            return name.StartsWith(RelationshipPrefix, StringComparison.Ordinal)
                ? Element.Attribute(OfficeXmlNamespaces.Relationships, name.Substring(RelationshipPrefix.Length)) : Element.Attribute(name);
        }

        internal double? ParseDouble(string name) => Parse(name, static text => OfficeRoundTripText.TryParseFinite(text, NumberStyles.Float, CultureInfo.InvariantCulture, out double value)
            ? value : throw new FormatException());

        internal bool? ReadBoolean(string name) => Parse(name, static text => XmlConvert.ToBoolean(text));

        private T? Parse<T>(string name, Func<string, T> parse) where T : struct {
            if (Attribute(name) is not string text) return null;
            try {
                return parse(text);
            } catch (Exception exception) when (exception is FormatException or OverflowException) {
                throw Unsupported(name);
            }
        }

        internal void SetText(string name, string text) {
            if (name.StartsWith(RelationshipPrefix, StringComparison.Ordinal)) Element.SetAttribute(OfficeXmlNamespaces.Relationships, name.Substring(RelationshipPrefix.Length), text);
            else Element.SetAttribute(name, ExcelSanitizer.EncodeAttributeXString(text));
        }

        internal uint ReadUnsigned(int size) {
            Align();
            return size switch { 1 => _input!.ReadByte(), 2 => _input!.ReadUInt16(), _ => _input!.ReadUInt32() };
        }

        internal void WriteUnsigned(uint value, int size) {
            Align();
            for (int index = 0; index < size; index++) _output.WriteByte((byte)(value >> index * 8));
        }

        internal double ReadDouble() {
            Align();
            return _input!.ReadDouble();
        }

        internal void WriteDouble(double value) {
            Align();
            XlsbPayloadWriter.WriteDouble(_output, value);
        }

        internal byte[] ReadBytes(uint count) {
            Align();
            return count <= Remaining ? _input!.ReadBytes((int)count) : throw new InvalidDataException($"The {Element.LocalName} record ends too early.");
        }

        internal void WriteBytes(byte[] value) {
            Align();
            _output.Write(value, 0, value.Length);
        }

        internal string ReadText() {
            Align();
            return _input!.ReadWideString(_options!, MaximumText);
        }

        internal void WriteText(string value) {
            Align();
            if (value.Length > MaximumText) throw new NotSupportedException($"Native XLSB generation cannot store a text of {value.Length} characters in a {Element.LocalName} element.");
            XlsbPayloadWriter.WriteWideString(_output, value);
        }

        internal uint ReadBits(int width) {
            while (_bitCount < width) {
                _bits |= (uint)_input!.ReadByte() << _bitCount;
                _bitCount += 8;
            }
            uint value = _bits & (1U << width) - 1U;
            _bits >>= width;
            _bitCount -= width;
            return value;
        }

        internal void WriteBits(uint value, int width) {
            _bits |= value << _bitCount;
            _bitCount += width;
            while (_bitCount >= 8) {
                _output.WriteByte((byte)_bits);
                _bits >>= 8;
                _bitCount -= 8;
            }
        }

        private void Align() {
            if (_bitCount != 0) throw new InvalidOperationException($"The bit fields of the {Element.LocalName} record don't fill whole bytes.");
        }

        #endregion

        /// <summary>Ends the record: every attribute, or every byte, must have been used.</summary>
        internal byte[] Complete() {
            Align();
            if (Reading) {
                if (_input!.Remaining != 0) throw new InvalidDataException($"The {Element.LocalName} record has {_input.Remaining} unexpected bytes.");
                return Array.Empty<byte>();
            }
            foreach (OfficeXmlAttribute attribute in Element.Attributes()) {
                if (XlsbEditorMarkup.IsIgnorable(attribute) || attribute.NamespaceUri == OfficeXmlNamespaces.KnownUri(OfficeXmlNamespaces.Relationships) && _known.Contains(RelationshipPrefix + attribute.LocalName)) continue;
                if (attribute.NamespaceUri.Length != 0 || !_known.Contains(attribute.LocalName)) throw Unsupported(attribute.LocalName);
            }
            return _output.ToArray();
        }

        internal NotSupportedException Unsupported(string name) =>
            new($"Native XLSB generation cannot encode '{name}' of a {Element.LocalName} element with the value '{Element.Attribute(name)}'.");

        private NotSupportedException Missing(string name) => new($"Native XLSB generation requires '{name}' on a {Element.LocalName} element.");

        private InvalidDataException Damaged(string name) => new($"The {Element.LocalName} record has an invalid value for '{name}'.");
    }
}
