using System.Xml.Linq;
using OfficeIMO.OpenXml.Internal;
using static OfficeIMO.Excel.SpreadsheetXml.SpreadsheetXmlContext;

namespace OfficeIMO.Excel.SpreadsheetXml;

/// <summary>Maps XML Spreadsheet appearance into the canonical Open XML workbook stylesheet.</summary>
internal static partial class SpreadsheetXmlStyles {
    internal static IReadOnlyDictionary<string, uint> Read(XElement? source, OfficeXmlNode styles, SpreadsheetXmlContext context) {
        var result = new Dictionary<string, uint>(StringComparer.Ordinal);
        if (source == null) return result;
        context.Inspect(source, new[] { "Style" }, Array.Empty<string>());
        var definitions = new Dictionary<string, XElement>(StringComparer.Ordinal);
        foreach (XElement style in source.Elements(Ss + "Style")) {
            context.Options.CancellationToken.ThrowIfCancellationRequested();
            if (definitions.Count >= context.Options.MaxStyles) throw new OfficeLimitExceededException(OfficeLimitOwners.Excel, "MaxStyles", context.Options.MaxStyles, message: "XML Spreadsheet exceeds MaxStyles.");
            string name = (string?)style.Attribute(Ss + "ID") ?? throw new InvalidDataException("Style has no ID.");
            if (definitions.ContainsKey(name)) throw new InvalidDataException("Duplicate XML Spreadsheet style.");
            definitions.Add(name, style);
        }
        foreach (string name in definitions.Keys) Resolve(name, new HashSet<string>(StringComparer.Ordinal));
        return result;

        uint Resolve(string name, HashSet<string> active) {
            if (result.TryGetValue(name, out uint existing)) return existing;
            if (!active.Add(name) || active.Count > 128) throw new InvalidDataException("Cyclic or excessive XML Spreadsheet style inheritance.");
            if (!definitions.TryGetValue(name, out XElement? element)) throw new InvalidDataException("Unknown parent style.");
            foreach (string child in new[] { "NumberFormat", "Font", "Interior", "Borders", "Alignment", "Protection" })
                if (element.Elements(Ss + child).Skip(1).Any()) throw new InvalidDataException("Duplicate style component.");
            context.Inspect(element, new[] { "NumberFormat", "Font", "Interior", "Borders", "Alignment", "Protection" }, new[] { "ID", "Name", "Parent" });
            string? parent = (string?)element.Attribute(Ss + "Parent");
            if (parent == null && name != "Default" && definitions.ContainsKey("Default")) parent = "Default";
            uint inherited = parent != null ? Resolve(parent, active) : 0;
            OfficeXmlNode cellFormats = styles.Child(Ns, "cellXfs");
            OfficeXmlNode cell = StyleAt(cellFormats, "xf", inherited).Clone();
            ReadAppearance(element, cell, styles, context);
            XElement? format = element.Element(Ss + "NumberFormat");
            if (format != null) {
                context.Inspect(format, Array.Empty<string>(), new[] { "Format" });
                cell.SetUInt32Attribute("numFmtId", NumberFormat(styles, (string?)format.Attribute(Ss + "Format") ?? "General", context));
                cell.SetBooleanAttribute("applyNumberFormat", true);
            }
            if (name == "Default" && cell.UInt32Attribute("fontId") is uint fontId) {
                // Font zero defines worksheet column metrics in Open XML, independently of the cell XF.
                OfficeXmlNode fonts = styles.Child(Ns, "fonts");
                OfficeXmlNode originalFont = fonts.Child(Ns, "font");
                fonts.InsertBefore(StyleAt(fonts, "font", fontId).Clone(), originalFont);
                originalFont.Remove();
            }
            uint value = AppendUnique(cellFormats, cell);
            active.Remove(name); result[name] = value;
            return value;
        }
    }

    internal static uint EnsureDateStyle(OfficeXmlNode styles, uint original, SpreadsheetXmlContext context) {
        if (context.DateStyles.TryGetValue(original, out uint existing)) return existing;
        OfficeXmlNode cellFormats = styles.Child(Ns, "cellXfs");
        OfficeXmlNode format = StyleAt(cellFormats, "xf", original).Clone();
        if ((format.UInt32Attribute("numFmtId") ?? 0) != 0) return original;
        format.SetUInt32Attribute("numFmtId", NumberFormat(styles, "yyyy-mm-dd\\Thh:mm:ss", context));
        format.SetBooleanAttribute("applyNumberFormat", true);
        return context.DateStyles[original] = AppendUnique(cellFormats, format);
    }

    private static uint NumberFormat(OfficeXmlNode styles, string code, SpreadsheetXmlContext context) {
        if (code.Length > 255) throw new InvalidDataException("XML Spreadsheet number format is too long.");
        string name = code.ToLowerInvariant();
        if (code.Length == 0 || name is "general" or "general number") return 0;
        if (name is "currency" or "euro currency")
            context.Approximate("Locale-dependent XML Spreadsheet " + code + " number format uses an explicit currency code.");
        code = name switch {
            "short date" => "m/d/yy", "long date" => "dddd, mmmm dd, yyyy", "general date" => "m/d/yy h:mm",
            "medium date" => "dd-mmm-yy", "short time" => "h:mm", "medium time" => "h:mm AM/PM", "long time" => "h:mm:ss",
            "fixed" => "0.00", "standard" => "#,##0.00", "percent" => "0.00%", "scientific" => "0.00E+00",
            "yes/no" => "\"Yes\";\"Yes\";\"No\"", "true/false" => "\"True\";\"True\";\"False\"", "on/off" => "\"On\";\"On\";\"Off\"",
            "currency" => "\"$\"#,##0.00", "euro currency" => "\"€\"#,##0.00",
            _ => code
        };
        OfficeXmlNode formats = styles.Child(Ns, "numFmts");
        if (formats.IsNone) formats = styles.InsertBefore(styles.CreateElement(Ns, "numFmts"), styles.FirstChild);
        uint next = 164;
        foreach (OfficeXmlNode item in formats.Children(Ns, "numFmt")) {
            uint id = item.UInt32Attribute("numFmtId") ?? 0;
            if (item.Attribute("formatCode") == code) return id;
            next = Math.Max(next, checked(id + 1));
        }
        OfficeXmlNode format = formats.CreateElement(Ns, "numFmt");
        format.SetUInt32Attribute("numFmtId", next);
        format.SetAttribute("formatCode", code);
        formats.Append(format);
        formats.SetInt32Attribute("count", formats.Children().Count);
        return next;
    }

    private static OfficeXmlNode GetOrAdd(OfficeXmlNode parent, string name, string[]? childOrder = null) {
        OfficeXmlNode child = parent.Child(Ns, name);
        if (child.Exists) return child;

        OfficeXmlNode before = default;
        if (childOrder != null) {
            int index = Array.IndexOf(childOrder, name);
            foreach (OfficeXmlNode sibling in parent.Children()) {
                if (sibling.NamespaceId == Ns && Array.IndexOf(childOrder, sibling.LocalName) > index) {
                    before = sibling;
                    break;
                }
            }
        }
        return parent.InsertBefore(parent.CreateElement(Ns, name), before);
    }

    private static OfficeXmlNode StyleAt(OfficeXmlNode collection, string itemName, uint index) {
        foreach (OfficeXmlNode item in collection.Children(Ns, itemName)) {
            if (index == 0) return item;
            index--;
        }
        throw new InvalidDataException("Invalid SpreadsheetML style index.");
    }

    private static uint AppendUnique(OfficeXmlNode collection, OfficeXmlNode value) {
        byte[] markup = value.OuterXml();
        uint index = 0;
        foreach (OfficeXmlNode item in collection.Children(Ns, value.LocalName)) {
            if (markup.AsSpan().SequenceEqual(item.OuterXml())) return index;
            index++;
        }
        collection.Append(value);
        collection.SetInt32Attribute("count", collection.Children().Count);
        return index;
    }

    internal static string StyleId(uint index) => "s" + index;
}
