using System.Collections;
using System.Globalization;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint.OpenXml;

namespace OfficeIMO.PowerPoint {
    /// <summary>
    ///     Reads and writes the custom properties part of a presentation directly.
    /// </summary>
    internal sealed class PowerPointCustomPropertyStore : IOfficeCustomPropertyStore {
        private const string PartName = "/docProps/custom.xml";
        private const string ContentType = "application/vnd.openxmlformats-officedocument.custom-properties+xml";
        private const string RelationshipType = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "custom-properties";
        private const string FormatId = "{D5CDD505-2E9C-101B-9397-08002B2CF9AE}";
        private const int C = OfficeXmlNamespaces.CustomProperties;
        private const int VT = OfficeXmlNamespaces.DocPropsVTypes;

        private readonly PowerPointDocument _document;

        internal PowerPointCustomPropertyStore(PowerPointDocument document) => _document = document;

        public int Count => Properties().Count();

        public bool TryGetValue(string name, out OfficeCustomProperty? value) {
            OfficeXmlNode property = Find(name);
            value = property.IsNone ? null : ReadValue(property);
            return !property.IsNone;
        }

        public bool Remove(string name) {
            OfficeXmlNode property = Find(name);
            if (property.IsNone) return false;
            _document.RequireEditablePackage();
            property.Remove();
            _document.MarkPackageEdited();
            return true;
        }

        public IReadOnlyList<KeyValuePair<string, OfficeCustomProperty>> Snapshot() =>
            Properties().Select(property => new KeyValuePair<string, OfficeCustomProperty>(property.Attribute("name") ?? string.Empty, ReadValue(property)))
                .ToList();

        public void Set(string name, OfficeCustomProperty value) {
            if (string.IsNullOrWhiteSpace(name)) throw new ArgumentException("A property name is required.", nameof(name));
            ArgumentNullException.ThrowIfNull(value);
            (string type, string text) = Encode(value);
            // Checked before anything changes, so a rejected value leaves the property as it was.
            RequireXmlText(name, nameof(name));
            RequireXmlText(text, nameof(value));
            OfficeXmlNode root = Root(create: true);
            OfficeXmlNode property = Find(name);
            if (property.IsNone) {
                int next = 2;
                foreach (OfficeXmlNode existing in Properties()) next = Math.Max(next, (existing.Int32Attribute("pid") ?? 1) + 1);
                property = root.Append(root.CreateElement(C, "property"));
                property.SetAttribute("fmtid", FormatId);
                property.SetInt32Attribute("pid", next);
                property.SetAttribute("name", name);
            }
            foreach (OfficeXmlNode child in property.Children().ToList()) child.Remove();
            property.Append(property.CreateElement(VT, type)).SetInnerText(text);
            _document.MarkPackageEdited();
        }

        private static void RequireXmlText(string text, string parameterName) {
            try {
                System.Xml.XmlConvert.VerifyXmlChars(text);
            } catch (System.Xml.XmlException exception) {
                throw new ArgumentException("The text has a character XML can't hold.", parameterName, exception);
            }
        }

        private static (string Type, string Text) Encode(OfficeCustomProperty property) => property.RawValue switch {
            string text => ("lpwstr", EscapeText(text)),
            bool flag => ("bool", flag ? "true" : "false"),
            int number => ("i4", number.ToString(CultureInfo.InvariantCulture)),
            long number => ("i8", number.ToString(CultureInfo.InvariantCulture)),
            uint number => ("ui4", number.ToString(CultureInfo.InvariantCulture)),
            ulong number => ("ui8", number.ToString(CultureInfo.InvariantCulture)),
            double number when !double.IsNaN(number) && !double.IsInfinity(number) => ("r8", number.ToString("R", CultureInfo.InvariantCulture)),
            float number when !float.IsNaN(number) && !float.IsInfinity(number) => ("r8", ((double)number).ToString("R", CultureInfo.InvariantCulture)),
            decimal number => ("decimal", number.ToString(CultureInfo.InvariantCulture)),
            DateTime date => ("filetime", (date.Kind == DateTimeKind.Local ? date.ToUniversalTime() : date).ToString("yyyy-MM-dd'T'HH:mm:ss.FFFFFFF'Z'", CultureInfo.InvariantCulture)),
            byte[] bytes => ("blob", Convert.ToBase64String(bytes)),
            _ when property.NumberInteger is long number => ("i8", number.ToString(CultureInfo.InvariantCulture)),
            _ => throw new ArgumentException("A custom property holds text, a number, a yes/no value, a date or binary data, not " + property.RawValue.GetType().Name + ".", "value")
        };

        private static OfficeCustomProperty ReadValue(OfficeXmlNode property) => OfficeCustomProperty.FromValue(ReadRawValue(property));

        private static object ReadRawValue(OfficeXmlNode property) {
            OfficeXmlNode value = property.FirstChild;
            while (!value.IsNone && value.NamespaceId != VT) value = value.NextSibling;
            string text = value.IsNone ? string.Empty : value.InnerText;
            switch (value.IsNone ? string.Empty : value.LocalName) {
                case "i1": case "i2": case "i4": case "int": case "ui1": case "ui2":
                    return int.TryParse(text, NumberStyles.Integer, CultureInfo.InvariantCulture, out int small) ? small : text;
                case "i8": case "ui4": case "uint": case "ui8":
                    if (long.TryParse(text, NumberStyles.Integer, CultureInfo.InvariantCulture, out long large)) return large;
                    return ulong.TryParse(text, NumberStyles.Integer, CultureInfo.InvariantCulture, out ulong unsignedLarge) ? unsignedLarge : text;
                case "decimal":
                    return decimal.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out decimal exact) ? exact : text;
                case "r4": case "r8":
                    return double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out double number) ? number : text;
                case "bool":
                    return text.Trim() is "true" or "1" ? true : text.Trim() is "false" or "0" ? false : text;
                case "filetime": case "date":
                    return DateTime.TryParse(text, CultureInfo.InvariantCulture, DateTimeStyles.AdjustToUniversal | DateTimeStyles.AssumeUniversal, out DateTime date)
                        ? DateTime.SpecifyKind(date, DateTimeKind.Utc) : text;
                case "lpwstr": case "bstr":
                    return UnescapeText(text);
                case "blob": case "oblob":
                    try {
                        return Convert.FromBase64String(text);
                    } catch (FormatException) {
                        return text;
                    }
                default:
                    return text;
            }
        }

        // Property text writes a character as _xHHHH_; _x005F_ is the underscore, so text that spells such a token
        // itself is written with its underscore escaped.
        private static bool IsEscapeToken(string text, int index) {
            if (index + 7 > text.Length || text[index] != '_' || text[index + 1] != 'x' || text[index + 6] != '_') return false;
            for (int digit = index + 2; digit < index + 6; digit++) {
                if (!Uri.IsHexDigit(text[digit])) return false;
            }
            return true;
        }

        private static string UnescapeText(string text) {
            if (text.IndexOf("_x", StringComparison.Ordinal) < 0) return text;
            var result = new System.Text.StringBuilder(text.Length);
            for (int index = 0; index < text.Length; index++) {
                if (IsEscapeToken(text, index)) {
                    result.Append((char)int.Parse(text.Substring(index + 2, 4), NumberStyles.HexNumber, CultureInfo.InvariantCulture));
                    index += 6;
                } else {
                    result.Append(text[index]);
                }
            }
            return result.ToString();
        }

        private static string EscapeText(string text) {
            if (text.IndexOf("_x", StringComparison.Ordinal) < 0) return text;
            var result = new System.Text.StringBuilder(text.Length + 7);
            for (int index = 0; index < text.Length; index++) {
                if (IsEscapeToken(text, index)) result.Append("_x005F_");
                else result.Append(text[index]);
            }
            return result.ToString();
        }

        private IEnumerable<OfficeXmlNode> Properties() {
            OfficeXmlNode root = Root(create: false);
            return root.IsNone ? Enumerable.Empty<OfficeXmlNode>() : root.Children(C, "property").ToList();
        }

        private OfficeXmlNode Find(string name) {
            ArgumentNullException.ThrowIfNull(name);
            foreach (OfficeXmlNode property in Properties()) {
                if (string.Equals(property.Attribute("name"), name, StringComparison.OrdinalIgnoreCase)) return property;
            }
            return default;
        }

        private OfficeXmlNode Root(bool create) {
            OfficeOpcEditablePackage package = create ? _document.RequireEditablePackage() : _document.RequireReadablePackage();
            string? part = package.GetRelatedPartName(null, RelationshipType);
            if (part == null || !package.PartExists(part)) {
                if (!create) return default;
                // A relationship to a missing part gets that part, so the package keeps one custom-properties relationship.
                bool related = part != null;
                part ??= PartName;
                if (!related && package.PartExists(part)) throw new InvalidDataException("The package has '" + part + "' without a custom-properties relationship.");
                package.CreateBinaryPart(part, ContentType, System.Text.Encoding.UTF8.GetBytes(
                    "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>"
                    + "<Properties xmlns=\"http://schemas.openxmlformats.org/officeDocument/2006/custom-properties\" "
                    + "xmlns:vt=\"http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes\"/>"));
                if (!related) package.AddRelationship(null, RelationshipType, part.Substring(1));
                _document.PackagePartAdded();
            }
            OfficeXmlNode root = PowerPointPartRef.Package(_document, part).Root;
            return root.Is(C, "Properties") ? root : throw new InvalidDataException("The custom properties part isn't valid.");
        }
    }

    public sealed partial class PowerPointDocument {
        private OfficeCustomPropertyCollection? _customProperties;

        /// <summary>
        ///     Gets the custom document properties, by case-insensitive name. Changes edit the presentation package directly.
        /// </summary>
        public OfficeCustomPropertyCollection CustomProperties {
            get {
                ThrowIfDisposed();
                return _customProperties ??= new OfficeCustomPropertyCollection(new PowerPointCustomPropertyStore(this));
            }
        }
    }
}
