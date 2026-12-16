using System.Globalization;
using System.Text;
using System.Xml;
using OfficeIMO.Core.Internal;
using OfficeIMO.Core.Internal.OpenXml;

namespace OfficeIMO.Word {
    /// <summary>Loads or writes the custom properties stored in a Word document.</summary>
    internal static class WordCustomProperties {
        private const int Properties = OfficeXmlNamespaces.CustomProperties;
        private const int Variant = OfficeXmlNamespaces.DocPropsVTypes;
        private const string FormatId = "{D5CDD505-2E9C-101B-9397-08002B2CF9AE}";
        private static readonly OfficeXmlChildOrder PropertyOrder = new(new[] { Properties }, new[] { "property" });

        internal static Dictionary<string, OfficeCustomProperty> Read(OfficeXmlNode root) {
            var result = new Dictionary<string, OfficeCustomProperty>();
            foreach (OfficeXmlNode property in root.Children(Properties, "property")) {
                result.Add(property.Attribute("name")!, ReadValue(property));
            }
            return result;
        }

        internal static void Write(WordDocument document) {
            Dictionary<string, OfficeCustomProperty> properties = document.CustomPropertyValues;
            if (properties.Count == 0) return;

            // Convert all values before editing the package.
            var pending = new Dictionary<string, (string Token, string Text)>(properties.Count, StringComparer.Ordinal);
            foreach (KeyValuePair<string, OfficeCustomProperty> property in properties) {
                pending.Add(property.Key, WriteValue(property.Value));
            }
            OfficeXmlNode root = document.GetCustomPropertiesRoot(create: true);
            if (root.IsNone) return;

            bool changed = false;
            var existing = new Dictionary<string, OfficeXmlNode>(StringComparer.Ordinal);
            var names = new List<string>();
            foreach (OfficeXmlNode property in root.Children(Properties, "property")) {
                string? name = property.Attribute("name");
                if (name != null && pending.ContainsKey(name) && !existing.ContainsKey(name)) {
                    existing.Add(name, property);
                    names.Add(name);
                } else {
                    // Properties outside the caller's current dictionary keep their original place.
                    names.Add(string.Empty);
                }
            }

            bool reorder = names.Count < pending.Count || !names.Skip(names.Count - pending.Count).SequenceEqual(pending.Keys);
            if (reorder) {
                foreach (OfficeXmlNode property in existing.Values) property.Remove();
            }
            foreach (KeyValuePair<string, (string Token, string Text)> property in pending) {
                if (!existing.TryGetValue(property.Key, out OfficeXmlNode element)) {
                    element = root.AddOrdered(Properties, "property", PropertyOrder);
                    element.SetAttribute("fmtid", FormatId);
                    element.SetAttribute("name", property.Key);
                    changed = true;
                } else {
                    if (reorder) {
                        element = root.InsertOrdered(element, PropertyOrder);
                        changed = true;
                    }
                    changed |= SetAttribute(element, "fmtid", FormatId);
                }

                (string token, string text) = property.Value;
                OfficeXmlNode first = element.FirstChild;
                while (first.Exists && !IsVariantValue(first)) first = first.NextSibling;
                bool sameValue = first.Is(Variant, token) && !HasAdditionalValues(first)
                    && (token == "vector" ? Encoding.UTF8.GetString(first.OuterXml()) == text : first.InnerText == text);
                if (!sameValue) {
                    OfficeXmlNode value = CreateValue(element, token, text);
                    element.InsertBefore(value, first.Exists ? first : element.FirstChild);
                    for (OfficeXmlNode child = first; child.Exists;) {
                        OfficeXmlNode next = child.NextSibling;
                        if (IsVariantValue(child)) child.Remove();
                        child = next;
                    }
                    changed = true;
                }
            }
            int id = 2;
            foreach (OfficeXmlNode element in root.Children(Properties, "property")) {
                changed |= SetAttribute(element, "pid", (id++).ToString(CultureInfo.InvariantCulture));
            }
            if (changed) document._ownedModel?.MarkChanged();
        }

        private static OfficeXmlNode CreateValue(OfficeXmlNode property, string token, string text) {
            if (token == "vector") {
                byte[] markup = Encoding.UTF8.GetBytes(text);
                OfficeXmlTree tree = OfficeXmlTree.Parse(markup, markup.Length, new OfficeXmlNamespaces.Table());
                return new OfficeXmlNode(tree, tree.Root);
            }

            OfficeXmlNode value = property.CreateElement(Variant, token);
            value.SetInnerText(text);
            return value;
        }

        private static bool HasAdditionalValues(OfficeXmlNode value) {
            for (OfficeXmlNode sibling = value.NextSibling; sibling.Exists; sibling = sibling.NextSibling) {
                if (IsVariantValue(sibling)) return true;
            }
            return false;
        }

        private static bool IsVariantValue(OfficeXmlNode node) => node.NamespaceId == Variant && !node.IsExtensionMarkup();

        private static bool SetAttribute(OfficeXmlNode node, string name, string value) {
            if (node.Attribute(name) == value) return false;
            node.SetAttribute(name, value);
            return true;
        }

        private static OfficeCustomProperty ReadValue(OfficeXmlNode node) {
            // Prefer these values in the same order for a property with more than one variant child.
            if (node.ChildText(Variant, "i4") is string i4) return new OfficeCustomProperty(int.Parse(i4, CultureInfo.CurrentCulture));
            if (node.ChildText(Variant, "filetime") is string fileTime) return new OfficeCustomProperty(DateTime.Parse(fileTime, CultureInfo.CurrentCulture).ToUniversalTime());
            if (node.ChildText(Variant, "r4") is string r4) return new OfficeCustomProperty(ReadDouble(r4));
            if (node.ChildText(Variant, "lpwstr") is string text) return new OfficeCustomProperty(text);
            if (node.ChildText(Variant, "bool") is string boolean) return new OfficeCustomProperty(bool.Parse(boolean));
            if (node.ChildText(Variant, "r8") is string r8) return new OfficeCustomProperty(ReadDouble(r8));
            if (node.ChildText(Variant, "i8") is string i8) return new OfficeCustomProperty(long.Parse(i8, CultureInfo.CurrentCulture));
            if (node.ChildText(Variant, "decimal") is string exact) return OfficeCustomProperty.FromValue(decimal.Parse(exact, NumberStyles.Float, CultureInfo.InvariantCulture));
            if (node.ChildText(Variant, "ui4") is string ui4) return OfficeCustomProperty.FromValue(uint.Parse(ui4, CultureInfo.InvariantCulture));
            if (node.ChildText(Variant, "ui8") is string ui8) return OfficeCustomProperty.FromValue(ulong.Parse(ui8, CultureInfo.InvariantCulture));
            if ((node.ChildText(Variant, "blob") ?? node.ChildText(Variant, "oblob")) is string blob) {
                return new OfficeCustomProperty(OfficeBase64.FromBase64String(blob));
            }
            if (node.Child(Variant, "vector") is { Exists: true } vector) {
                return OfficeCustomProperty.FromVector(Encoding.UTF8.GetString(vector.OuterXml()));
            }
            if (node.Child(Variant, "empty").Exists) return new OfficeCustomProperty(string.Empty);
            if (node.ChildText(Variant, "date") is string date) return new OfficeCustomProperty(DateTime.Parse(date, CultureInfo.CurrentCulture).ToUniversalTime());
            return new OfficeCustomProperty(string.Empty);
        }

        private static double ReadDouble(string text) =>
            OfficeRoundTripText.ParseDouble(text, NumberStyles.Float | NumberStyles.AllowThousands, CultureInfo.InvariantCulture);

        private static (string Token, string Text) WriteValue(OfficeCustomProperty property) {
            if (property.PropertyType == OfficeCustomPropertyType.Text && property.VectorMarkup is { } markup
                && Equals(property.RawValue, markup)) return ("vector", markup);

            object value = property.RawValue;
            switch (property.PropertyType) {
                case OfficeCustomPropertyType.Text:
                    return ("lpwstr", Convert.ToString(value, CultureInfo.InvariantCulture) ?? string.Empty);
                case OfficeCustomPropertyType.Binary:
                    byte[] bytes = value is byte[] binary
                        ? binary
                        : OfficeBase64.FromBase64String(Convert.ToString(value, CultureInfo.InvariantCulture) ?? string.Empty);
                    return ("blob", Convert.ToBase64String(bytes));
                case OfficeCustomPropertyType.YesNo when value is bool boolean:
                    return ("bool", XmlConvert.ToString(boolean));
                case OfficeCustomPropertyType.DateTime when value is DateTime date:
                    return ("filetime", date.ToString("s", CultureInfo.InvariantCulture) + "Z");
                case OfficeCustomPropertyType.NumberInteger when value is int integer:
                    return ("i4", integer.ToString(CultureInfo.InvariantCulture));
                case OfficeCustomPropertyType.NumberInteger when value is long integer:
                    return ("i8", integer.ToString(CultureInfo.InvariantCulture));
                case OfficeCustomPropertyType.NumberInteger when value is uint integer:
                    return ("ui4", integer.ToString(CultureInfo.InvariantCulture));
                case OfficeCustomPropertyType.NumberInteger when value is ulong integer:
                    return ("ui8", integer.ToString(CultureInfo.InvariantCulture));
                case OfficeCustomPropertyType.NumberDouble when value is double number:
                    return ("r4", OfficeRoundTripText.Format(number, CultureInfo.InvariantCulture));
                case OfficeCustomPropertyType.NumberDouble when value is decimal number:
                    return ("decimal", number.ToString(CultureInfo.InvariantCulture));
                case OfficeCustomPropertyType.YesNo:
                case OfficeCustomPropertyType.DateTime:
                case OfficeCustomPropertyType.NumberInteger:
                case OfficeCustomPropertyType.NumberDouble:
                    throw new InvalidDataException("propertyValue of uknown ");
                default:
                    return value switch {
                        bool boolean => ("bool", XmlConvert.ToString(boolean)),
                        string text => ("lpwstr", text),
                        DateTime date => ("filetime", date.ToString("s", CultureInfo.InvariantCulture) + "Z"),
                        int integer => ("i4", integer.ToString(CultureInfo.InvariantCulture)),
                        long integer => ("i8", integer.ToString(CultureInfo.InvariantCulture)),
                        double number => ("r4", OfficeRoundTripText.Format(number, CultureInfo.InvariantCulture)),
                        byte[] inferredBytes => ("blob", Convert.ToBase64String(inferredBytes)),
                        _ => throw new InvalidDataException("propertyValue of uknown ")
                    };
            }
        }
    }
}
