using DocumentFormat.OpenXml.CustomProperties;
using OfficeIMO.Core.Internal;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using System.Globalization;
using System.Text;

namespace OfficeIMO.Excel {
    /// <summary>
    /// Represents a custom workbook property value.
    /// </summary>
    public sealed class ExcelCustomProperty {
        private object? _value;
        private ExcelCustomPropertyType _propertyType;
        private Action? _changed;
        private OfficeXmlNode _sourceProperty;
        private byte[]? _sourceBinary;
        private bool _valueChanged;

        /// <summary>
        /// Gets or sets the raw value of the custom property.
        /// </summary>
        public object? Value {
            get => _value;
            set {
                if (!Equals(_value, value)) {
                    _value = value;
                    MarkChanged();
                }
            }
        }

        /// <summary>
        /// Gets the custom property value type.
        /// </summary>
        public ExcelCustomPropertyType PropertyType {
            get => _propertyType;
            set {
                if (_propertyType != value) {
                    _propertyType = value;
                    MarkChanged();
                }
            }
        }

        /// <summary>
        /// Gets the value as a date/time when the property type is a date.
        /// </summary>
        public DateTime? Date => Value is DateTime value ? value : null;

        /// <summary>
        /// Gets the value as an integer when the property type is an integer.
        /// </summary>
        public int? NumberInteger => Value is int value ? value : null;

        /// <summary>
        /// Gets a floating point value as a double. For decimal variants, <see cref="Value"/> retains the exact decimal.
        /// </summary>
        public double? NumberDouble => Value is double value ? value : Value is decimal number ? (double)number : null;

        /// <summary>
        /// Gets the value as text when the property type is textual.
        /// </summary>
        public string? Text => Value is string value ? value : null;

        /// <summary>
        /// Gets the value as a boolean when the property type is YesNo.
        /// </summary>
        public bool? Bool => Value is bool value ? value : null;

        /// <summary>
        /// Gets the value as binary data when the property type is Binary.
        /// </summary>
        public byte[]? Binary => Value is byte[] value ? (byte[])value.Clone() : null;

        /// <summary>
        /// Creates an empty custom property.
        /// </summary>
        public ExcelCustomProperty() {
            _value = string.Empty;
            _propertyType = ExcelCustomPropertyType.Text;
        }

        /// <summary>
        /// Creates a custom property with the specified value and type.
        /// </summary>
        public ExcelCustomProperty(object? value, ExcelCustomPropertyType propertyType) {
            _value = value;
            _propertyType = propertyType;
        }

        /// <summary>
        /// Creates a string custom property.
        /// </summary>
        public ExcelCustomProperty(string value) : this(value, ExcelCustomPropertyType.Text) { }

        /// <summary>
        /// Creates a boolean custom property.
        /// </summary>
        public ExcelCustomProperty(bool value) : this(value, ExcelCustomPropertyType.YesNo) { }

        /// <summary>
        /// Creates a date/time custom property.
        /// </summary>
        public ExcelCustomProperty(DateTime value) : this(value, ExcelCustomPropertyType.DateTime) { }

        /// <summary>
        /// Creates an integer custom property.
        /// </summary>
        public ExcelCustomProperty(int value) : this(value, ExcelCustomPropertyType.NumberInteger) { }

        /// <summary>
        /// Creates a floating point custom property.
        /// </summary>
        public ExcelCustomProperty(double value) : this(value, ExcelCustomPropertyType.NumberDouble) { }

        /// <summary>
        /// Creates a binary custom property.
        /// </summary>
        public ExcelCustomProperty(byte[] value) : this(value == null ? throw new ArgumentNullException(nameof(value)) : (byte[])value.Clone(), ExcelCustomPropertyType.Binary) { }

        private const int VariantTypes = OfficeXmlNamespaces.DocPropsVTypes;
        private static readonly string[] VariantReadOrder = {
            "i4", "i8", "i2", "i1", "int", "ui1", "ui2", "ui4", "uint", "ui8",
            "filetime", "date", "r4", "r8", "decimal", "lpwstr", "lpstr", "bstr", "bool", "blob", "oblob"
        };

        internal ExcelCustomProperty(OfficeXmlNode property) {
            _sourceProperty = CopyProperty(property);
            LoadValue(property);
            _sourceBinary = _value is byte[] bytes ? (byte[])bytes.Clone() : null;
        }

        private static object BoxInt64(long value) =>
            value is >= int.MinValue and <= int.MaxValue ? (object)(int)value : value;

        private void LoadValue(OfficeXmlNode property) {
            foreach (string variant in VariantReadOrder) {
                OfficeXmlNode node = property.Child(VariantTypes, variant);
                if (node.IsNone) continue;
                string text = node.InnerText;
                (object Value, ExcelCustomPropertyType Type) decoded = variant switch {
                    "i4" or "int" => (int.Parse(text, CultureInfo.InvariantCulture), ExcelCustomPropertyType.NumberInteger),
                    "i8" => (BoxInt64(long.Parse(text, CultureInfo.InvariantCulture)), ExcelCustomPropertyType.NumberInteger),
                    "i2" => ((int)short.Parse(text, CultureInfo.InvariantCulture), ExcelCustomPropertyType.NumberInteger),
                    "i1" => ((int)sbyte.Parse(text, CultureInfo.InvariantCulture), ExcelCustomPropertyType.NumberInteger),
                    "ui1" => (byte.Parse(text, CultureInfo.InvariantCulture), ExcelCustomPropertyType.NumberInteger),
                    "ui2" => (ushort.Parse(text, CultureInfo.InvariantCulture), ExcelCustomPropertyType.NumberInteger),
                    "ui4" => (uint.Parse(text, CultureInfo.InvariantCulture), ExcelCustomPropertyType.NumberInteger),
                    "uint" or "ui8" => (ulong.Parse(text, CultureInfo.InvariantCulture), ExcelCustomPropertyType.NumberInteger),
                    "filetime" or "date" => (DateTime.Parse(text, CultureInfo.InvariantCulture).ToUniversalTime(), ExcelCustomPropertyType.DateTime),
                    "r4" or "r8" => (OfficeRoundTripText.ParseDouble(text, NumberStyles.Float | NumberStyles.AllowThousands, CultureInfo.InvariantCulture), ExcelCustomPropertyType.NumberDouble),
                    "decimal" => (decimal.Parse(text, NumberStyles.Float, CultureInfo.InvariantCulture), ExcelCustomPropertyType.NumberDouble),
                    "bool" => (ParseBooleanProperty(text), ExcelCustomPropertyType.YesNo),
                    "blob" or "oblob" => (ParseBinaryProperty(text), ExcelCustomPropertyType.Binary),
                    _ => (text, ExcelCustomPropertyType.Text)
                };
                (_value, _propertyType) = decoded;
                return;
            }

            _value = property.InnerText;
            _propertyType = ExcelCustomPropertyType.Text;
        }

        private static OfficeXmlNode CopyProperty(OfficeXmlNode source) {
            OfficeXmlTree tree;
            if (source.Tree is { } owned) {
                tree = OfficeXmlTree.CopyElement(owned, source.Node);
            } else {
                byte[] markup = source.OuterXml();
                tree = OfficeXmlTree.Parse(markup, markup.Length, new OfficeXmlNamespaces.Table());
            }
            return new OfficeXmlNode(tree, tree.Root);
        }

        /// <summary>Refreshes saved metadata without detaching the caller's live property object.</summary>
        internal void ReloadFrom(ExcelCustomProperty property) {
            _value = property._value;
            _propertyType = property._propertyType;
            _sourceProperty = property._sourceProperty;
            _sourceBinary = property._sourceBinary;
            _valueChanged = false;
        }

        internal void SetChangeHandler(Action? changed) {
            _changed = changed;
        }

        /// <summary>Retains native metadata and untouched variants; an explicit value edit replaces only the value payload.</summary>
        internal OfficeXmlNode CreateXmlNode(string name, OfficeXmlNode root, OfficeXmlNode replaced = default) {
            OfficeXmlNode metadata = _sourceProperty.Exists ? _sourceProperty : replaced;
            OfficeXmlNode property = metadata.Exists ? CopyProperty(metadata) : root.CreateElement(OfficeXmlNamespaces.CustomProperties, "property");
            if (metadata.IsNone) property.SetAttribute("fmtid", "{D5CDD505-2E9C-101B-9397-08002B2CF9AE}");
            property.SetAttribute("name", System.Xml.XmlConvert.VerifyXmlChars(name));
            if (_sourceProperty.Exists && !_valueChanged && !HasInPlaceBinaryEdit) return property;

            while (property.FirstChild is { Exists: true } previous) previous.Remove();
            (string variant, string text) = WriteVariant();
            OfficeXmlNode element = property.CreateElement(VariantTypes, variant);
            element.SetInnerText(System.Xml.XmlConvert.VerifyXmlChars(text));
            property.Append(element);
            return property;
        }

        internal bool HasInPlaceBinaryEdit =>
            _value is byte[] bytes && (_sourceBinary == null || !bytes.AsSpan().SequenceEqual(_sourceBinary));

        // The legacy XLS preservation check still compares the SDK property's markup.
        internal CustomDocumentProperty ToOpenXml(string name) {
            OfficeXmlNode root = OfficeXmlNode.FromSdk(new Properties());
            return new CustomDocumentProperty(Encoding.UTF8.GetString(CreateXmlNode(name, root).OuterXml()));
        }

        private (string Name, string Text) WriteVariant() => PropertyType switch {
            ExcelCustomPropertyType.DateTime => ("filetime", string.Format(CultureInfo.InvariantCulture, "{0:s}Z", Convert.ToDateTime(Value, CultureInfo.InvariantCulture).ToUniversalTime())),
            ExcelCustomPropertyType.NumberInteger => WriteIntegerVariant(Value),
            ExcelCustomPropertyType.NumberDouble when Value is decimal number => ("decimal", number.ToString(CultureInfo.InvariantCulture)),
            ExcelCustomPropertyType.NumberDouble => ("r8", InvariantNumberText.Get(OfficeRoundTripText.ToDouble(Value, CultureInfo.InvariantCulture))),
            ExcelCustomPropertyType.YesNo => ("bool", Convert.ToBoolean(Value, CultureInfo.InvariantCulture) ? "true" : "false"),
            ExcelCustomPropertyType.Binary => ("blob", Convert.ToBase64String(GetBinaryValue())),
            _ => ("lpwstr", Convert.ToString(Value, CultureInfo.InvariantCulture) ?? string.Empty)
        };

        private static (string Name, string Text) WriteIntegerVariant(object? value) {
            switch (value) {
                case byte number: return ("ui1", number.ToString(CultureInfo.InvariantCulture));
                case ushort number: return ("ui2", number.ToString(CultureInfo.InvariantCulture));
                case ulong number: return ("ui8", number.ToString(CultureInfo.InvariantCulture));
                case uint number: return ("ui4", number.ToString(CultureInfo.InvariantCulture));
                default:
                    long integer = Convert.ToInt64(value, CultureInfo.InvariantCulture);
                    return (integer >= int.MinValue && integer <= int.MaxValue ? "i4" : "i8", InvariantNumberText.Get(integer));
            }
        }

        private static bool ParseBooleanProperty(string text) {
            if (bool.TryParse(text, out bool result)) {
                return result;
            }

            if (int.TryParse(text, NumberStyles.Integer, CultureInfo.InvariantCulture, out int numeric) && (numeric == 0 || numeric == 1)) {
                return numeric == 1;
            }

            throw new FormatException($"The custom property boolean value '{text}' is not valid.");
        }

        private static byte[] ParseBinaryProperty(string? text) {
            return string.IsNullOrEmpty(text)
                ? Array.Empty<byte>()
                : Convert.FromBase64String(text);
        }

        private byte[] GetBinaryValue() {
            return Value is byte[] bytes
                ? bytes
                : Convert.FromBase64String(Convert.ToString(Value, CultureInfo.InvariantCulture) ?? string.Empty);
        }

        private void MarkChanged() {
            _valueChanged = true;
            _changed?.Invoke();
        }
    }
}
