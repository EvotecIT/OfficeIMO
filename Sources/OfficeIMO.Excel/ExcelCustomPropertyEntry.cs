using OfficeIMO.Core.Internal;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using System.Globalization;

namespace OfficeIMO.Excel {
    /// <summary>
    /// A custom property of a workbook with the source markup it was read from, so an unchanged property saves as it was.
    /// </summary>
    internal sealed class ExcelCustomPropertyEntry {
        private readonly OfficeCustomProperty _property;
        private readonly OfficeXmlNode _sourceProperty;

        internal ExcelCustomPropertyEntry(OfficeCustomProperty property) {
            _property = property ?? throw new ArgumentNullException(nameof(property));
        }

        internal OfficeCustomProperty Property => _property;

        private const int VariantTypes = OfficeXmlNamespaces.DocPropsVTypes;
        private static readonly string[] VariantReadOrder = {
            "i4", "i8", "i2", "i1", "int", "ui1", "ui2", "ui4", "uint", "ui8",
            "filetime", "date", "r4", "r8", "decimal", "lpwstr", "lpstr", "bstr", "bool", "blob", "oblob"
        };

        internal ExcelCustomPropertyEntry(OfficeXmlNode property) {
            _sourceProperty = CopyProperty(property);
            _property = LoadValue(property);
        }

        private static object BoxInt64(long value) =>
            value is >= int.MinValue and <= int.MaxValue ? (object)(int)value : value;

        private static OfficeCustomProperty LoadValue(OfficeXmlNode property) {
            foreach (string variant in VariantReadOrder) {
                OfficeXmlNode node = property.Child(VariantTypes, variant);
                if (node.IsNone) continue;
                string text = node.InnerText;
                (object Value, OfficeCustomPropertyType Type) decoded = variant switch {
                    "i4" or "int" => (int.Parse(text, CultureInfo.InvariantCulture), OfficeCustomPropertyType.NumberInteger),
                    "i8" => (BoxInt64(long.Parse(text, CultureInfo.InvariantCulture)), OfficeCustomPropertyType.NumberInteger),
                    "i2" => ((int)short.Parse(text, CultureInfo.InvariantCulture), OfficeCustomPropertyType.NumberInteger),
                    "i1" => ((int)sbyte.Parse(text, CultureInfo.InvariantCulture), OfficeCustomPropertyType.NumberInteger),
                    "ui1" => (byte.Parse(text, CultureInfo.InvariantCulture), OfficeCustomPropertyType.NumberInteger),
                    "ui2" => (ushort.Parse(text, CultureInfo.InvariantCulture), OfficeCustomPropertyType.NumberInteger),
                    "ui4" => (uint.Parse(text, CultureInfo.InvariantCulture), OfficeCustomPropertyType.NumberInteger),
                    "uint" or "ui8" => (ulong.Parse(text, CultureInfo.InvariantCulture), OfficeCustomPropertyType.NumberInteger),
                    "filetime" or "date" => (DateTime.Parse(text, CultureInfo.InvariantCulture).ToUniversalTime(), OfficeCustomPropertyType.DateTime),
                    "r4" or "r8" => (OfficeRoundTripText.ParseDouble(text, NumberStyles.Float | NumberStyles.AllowThousands, CultureInfo.InvariantCulture), OfficeCustomPropertyType.NumberDouble),
                    "decimal" => (decimal.Parse(text, NumberStyles.Float, CultureInfo.InvariantCulture), OfficeCustomPropertyType.NumberDouble),
                    "bool" => (ParseBooleanProperty(text), OfficeCustomPropertyType.YesNo),
                    "blob" or "oblob" => (ParseBinaryProperty(text), OfficeCustomPropertyType.Binary),
                    _ => (text, OfficeCustomPropertyType.Text)
                };
                return new OfficeCustomProperty(decoded.Value, decoded.Type);
            }

            return new OfficeCustomProperty(property.InnerText);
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

        /// <summary>Retains native metadata and untouched variants; an explicit value edit replaces only the value payload.</summary>
        internal OfficeXmlNode CreateXmlNode(string name, OfficeXmlNode root, OfficeXmlNode replaced = default) {
            OfficeXmlNode metadata = _sourceProperty.Exists ? _sourceProperty : replaced;
            OfficeXmlNode property = metadata.Exists ? CopyProperty(metadata) : root.CreateElement(OfficeXmlNamespaces.CustomProperties, "property");
            if (metadata.IsNone) property.SetAttribute("fmtid", "{D5CDD505-2E9C-101B-9397-08002B2CF9AE}");
            property.SetAttribute("name", System.Xml.XmlConvert.VerifyXmlChars(name));
            if (_sourceProperty.Exists) return property;

            while (property.FirstChild is { Exists: true } previous) previous.Remove();
            (string variant, string text) = WriteVariant();
            OfficeXmlNode element = property.CreateElement(VariantTypes, variant);
            element.SetInnerText(System.Xml.XmlConvert.VerifyXmlChars(text));
            property.Append(element);
            return property;
        }

        private (string Name, string Text) WriteVariant() => _property.PropertyType switch {
            OfficeCustomPropertyType.DateTime => ("filetime", string.Format(CultureInfo.InvariantCulture, "{0:s}Z", Convert.ToDateTime(_property.RawValue, CultureInfo.InvariantCulture).ToUniversalTime())),
            OfficeCustomPropertyType.NumberInteger => WriteIntegerVariant(_property.RawValue),
            OfficeCustomPropertyType.NumberDouble when _property.RawValue is decimal number => ("decimal", number.ToString(CultureInfo.InvariantCulture)),
            OfficeCustomPropertyType.NumberDouble => ("r8", InvariantNumberText.Get(OfficeRoundTripText.ToDouble(_property.RawValue, CultureInfo.InvariantCulture))),
            OfficeCustomPropertyType.YesNo => ("bool", Convert.ToBoolean(_property.RawValue, CultureInfo.InvariantCulture) ? "true" : "false"),
            OfficeCustomPropertyType.Binary => ("blob", Convert.ToBase64String(GetBinaryValue())),
            _ => ("lpwstr", Convert.ToString(_property.RawValue, CultureInfo.InvariantCulture) ?? string.Empty)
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
                : OfficeBase64.FromBase64String(text!);
        }

        private byte[] GetBinaryValue() {
            return _property.RawValue is byte[] bytes
                ? bytes
                : OfficeBase64.FromBase64String(Convert.ToString(_property.RawValue, CultureInfo.InvariantCulture) ?? string.Empty);
        }
    }
}
