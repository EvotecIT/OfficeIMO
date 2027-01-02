using System.Globalization;
using System.Xml.Linq;
using OfficeIMO.Core.Internal.OpenXml;

namespace OfficeIMO.Excel {
    /// <summary>The cell formats of one version of a workbook by what they look like, whatever their numbers.</summary>
    internal sealed class ExcelMergeStyles {
        internal static readonly XNamespace S = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        private static readonly (string Attribute, string List)[] Components = { ("fontId", "fonts"), ("fillId", "fills"), ("borderId", "borders") };
        private readonly XElement? _root;
        private readonly Dictionary<string, string> _meanings = new(StringComparer.Ordinal);
        private readonly Dictionary<string, Dictionary<string, int>> _indexes = new(StringComparer.Ordinal);

        internal ExcelMergeStyles(XElement? root) => _root = root;

        internal string Format(string? index) => Meaning("cellXfs", index, CellFormat);
        internal string Differential(string? index) => Meaning("dxfs", index, static item => Canonical(item));

        private string Meaning(string list, string? index, Func<XElement, string> read) {
            string key = list + (index ?? "0");
            if (_meanings.TryGetValue(key, out string? known)) return known;
            XElement? item = Item(list, index);
            return _meanings[key] = item == null ? "none" : read(item);
        }

        private XElement? Item(string list, string? index) =>
            int.TryParse(index ?? "0", NumberStyles.None, CultureInfo.InvariantCulture, out int position) ? _root?.Element(S + list)?.Elements().ElementAtOrDefault(position) : null;

        private string CellFormat(XElement format) {
            string number = NumberFormat((string?)format.Attribute("numFmtId"));
            string components = string.Join("|", Components.Select(component => Meaning(component.List, (string?)format.Attribute(component.Attribute), static item => Canonical(item))));
            string rest = string.Join("|", format.Elements().Select(Canonical)) + (string?)format.Attribute("quotePrefix") + (string?)format.Attribute("pivotButton");
            return number + "|" + components + "|" + rest + "|" + StyleName((string?)format.Attribute("xfId"));
        }

        private string NumberFormat(string? id) => (string?)_root?.Element(S + "numFmts")?.Elements(S + "numFmt").FirstOrDefault(format => (string?)format.Attribute("numFmtId") == id)?.Attribute("formatCode") is { Length: > 0 } code
            ? "code " + code : "built-in " + (id ?? "0");

        private XElement? NamedStyle(string? index) => _root?.Element(S + "cellStyles")?.Elements(S + "cellStyle").FirstOrDefault(style => (string?)style.Attribute("xfId") == (index ?? "0"));
        private string StyleName(string? index) => (string?)NamedStyle(index)?.Attribute("name") ?? "Normal";

        /// <summary>Markup without the defaults some programs write out and others leave away.</summary>
        internal static string Canonical(XElement element) {
            IEnumerable<string> attributes = element.Attributes().Where(static attribute => !attribute.IsNamespaceDeclaration && !IsDefault(attribute))
                .OrderBy(static attribute => attribute.Name.LocalName, StringComparer.Ordinal).Select(static attribute => attribute.Name.LocalName + "=" + attribute.Value);
            IEnumerable<string> children = element.Elements().Select(Canonical).Where(static child => child.Length > 0);
            if (element.Name.LocalName == "font") children = children.OrderBy(static child => child, StringComparer.Ordinal);
            string content = string.Join(",", attributes) + "(" + string.Concat(children) + ")" + (element.HasElements ? string.Empty : element.Value);
            bool optional = element.Name.LocalName is "alignment" or "protection" or "left" or "right" or "top" or "bottom" or "diagonal";
            if (optional && (content == "()" || element.Name.LocalName is not ("alignment" or "protection") && element.Attribute("style")?.Value is null or "none")) return string.Empty;
            return element.Name.LocalName + "[" + content + "]";
        }

        private static bool IsDefault(XAttribute attribute) => attribute.Value switch {
            "0" or "false" => attribute.Name.LocalName is not ("theme" or "indexed" or "locked" or "val" or "numFmtId"),
            "general" => true,
            "bottom" => attribute.Name.LocalName == "vertical",
            "1" or "true" => attribute.Name.LocalName == "locked",
            "none" => attribute.Name.LocalName == "style",
            _ => attribute.Name.LocalName == "count"
        };

        // ---- Copying into this version -----------------------------------------------------------------------------

        /// <summary>This version's number for a cell format of another one, added when it is new.</summary>
        internal string ImportFormat(ExcelMergeStyles source, string? index) {
            string meaning = source.Format(index);
            if (source.Item("cellXfs", index) is not { } format || _root == null) return "0";
            Dictionary<string, int> known = Index("cellXfs", CellFormat);
            if (known.TryGetValue(meaning, out int existing)) return Text(existing);
            XElement copy = ImportComponents(source, format);
            copy.SetAttributeValue("xfId", ImportNamedStyle(source, (string?)format.Attribute("xfId")));
            return Text(Append("cellXfs", copy, meaning));
        }

        internal string ImportDifferential(ExcelMergeStyles source, string? index) {
            if (source.Item("dxfs", index) is not { } format || _root == null) return "0";
            string meaning = Canonical(format);
            return Text(Index("dxfs", Canonical).TryGetValue(meaning, out int existing) ? existing : Append("dxfs", new XElement(format), meaning));
        }

        private XElement ImportComponents(ExcelMergeStyles source, XElement format) {
            var copy = new XElement(format);
            foreach ((string attribute, string list) in Components) {
                if (source.Item(list, (string?)format.Attribute(attribute)) is not { } item) continue;
                string meaning = Canonical(item);
                copy.SetAttributeValue(attribute, Text(Index(list, Canonical).TryGetValue(meaning, out int existing) ? existing : Append(list, new XElement(item), meaning)));
            }
            string id = (string?)format.Attribute("numFmtId") ?? "0", code = source.NumberFormat(id);
            if (!code.StartsWith("code ", StringComparison.Ordinal)) return copy;
            code = code.Substring(5);
            XElement formats = List("numFmts");
            XElement? same = formats.Elements().FirstOrDefault(item => (string?)item.Attribute("formatCode") == code);
            if (same == null) {
                int next = formats.Elements().Select(static item => (int?)item.Attribute("numFmtId") ?? 0).Append(163).Max() + 1;
                formats.Add(same = new XElement(S + "numFmt", new XAttribute("numFmtId", next), new XAttribute("formatCode", code)));
                Count(formats);
            }
            copy.SetAttributeValue("numFmtId", (string)same.Attribute("numFmtId")!);
            return copy;
        }

        private string ImportNamedStyle(ExcelMergeStyles source, string? index) {
            string name = source.StyleName(index);
            XElement? own = List("cellStyles").Elements().FirstOrDefault(style => (string?)style.Attribute("name") == name);
            if (own != null) return (string?)own.Attribute("xfId") ?? "0";
            if (source.NamedStyle(index) is not { } style || source.Item("cellStyleXfs", index) is not { } format) return "0";
            string added = Text(Append("cellStyleXfs", ImportComponents(source, format), null));
            var copy = new XElement(style);
            copy.SetAttributeValue("xfId", added);
            List("cellStyles").Add(copy);
            Count(List("cellStyles"));
            return added;
        }

        private Dictionary<string, int> Index(string list, Func<XElement, string> read) {
            if (_indexes.TryGetValue(list, out Dictionary<string, int>? index)) return index;
            index = new Dictionary<string, int>(StringComparer.Ordinal);
            int position = 0;
            foreach (XElement item in List(list).Elements()) {
                string meaning = read(item);
                if (!index.ContainsKey(meaning)) index.Add(meaning, position);
                position++;
            }
            _indexes.Add(list, index);
            return index;
        }

        private int Append(string list, XElement item, string? meaning) {
            XElement items = List(list);
            int position = items.Elements().Count();
            items.Add(item);
            Count(items);
            if (meaning != null && _indexes.TryGetValue(list, out Dictionary<string, int>? index)) index[meaning] = position;
            IsChanged = true;
            return position;
        }

        internal bool IsChanged { get; private set; }

        private void Count(XElement items) {
            items.SetAttributeValue("count", items.Elements().Count());
            IsChanged = true;
        }

        private static readonly string[] Lists = { "numFmts", "fonts", "fills", "borders", "cellStyleXfs", "cellXfs", "cellStyles", "dxfs", "tableStyles", "colors", "extLst" };

        private XElement List(string name) {
            if (_root!.Element(S + name) is { } list) return list;
            list = new XElement(S + name);
            int place = Array.IndexOf(Lists, name);
            XElement? before = _root.Elements().LastOrDefault(element => Array.IndexOf(Lists, element.Name.LocalName) is var other && other >= 0 && other < place);
            if (before == null) _root.AddFirst(list);
            else before.AddAfterSelf(list);
            return list;
        }

        /// <summary>Adds the table styles the other version made. The name of one both versions define differently, or null.</summary>
        internal string? ImportTableStyles(ExcelMergeStyles source, ExcelMergeStyles ancestor) {
            foreach (XElement style in source.TableStyles()) {
                string? name = (string?)style.Attribute("name");
                string meaning = source.TableStyle(style);
                XElement? own = TableStyles().FirstOrDefault(item => (string?)item.Attribute("name") == name), old = ancestor.TableStyles().FirstOrDefault(item => (string?)item.Attribute("name") == name);
                if (own != null && TableStyle(own) == meaning || old != null && ancestor.TableStyle(old) == meaning) continue;
                if (own != null) return name;
                var copy = new XElement(style);
                foreach (XAttribute reference in copy.Elements().Attributes("dxfId")) reference.Value = ImportDifferential(source, reference.Value);
                List("tableStyles").Add(copy);
                Count(List("tableStyles"));
            }
            return null;
        }

        /// <summary>Takes over the named styles the other version changed or added, and its default format. Returns those both changed.</summary>
        internal List<string> ImportNamedStyles(ExcelMergeStyles source, ExcelMergeStyles ancestor) {
            var conflicts = new List<string>();
            if (_root == null) return conflicts;
            string before = ancestor.Format(null), mine = Format(null), theirs = source.Format(null);
            if (theirs != before && theirs != mine && mine == before && Item("cellXfs", null) is { } own && source.Item("cellXfs", null) is { } other) {
                // The first font is also the unit of column widths.
                if (Item("fonts", null) is { } font && source.Item("fonts", null) is { } newFont && ancestor.Item("fonts", null) is { } oldFont && Canonical(font) == Canonical(oldFont)) font.ReplaceWith(new XElement(newFont));
                _indexes.Clear();
                _meanings.Clear();
                XElement format = ImportComponents(source, other);
                format.SetAttributeValue("xfId", (string?)own.Attribute("xfId"));
                own.ReplaceWith(format);
                IsChanged = true;
            }
            foreach (XElement style in source.NamedStyles()) {
                string name = (string?)style.Attribute("name") ?? string.Empty;
                string? index = (string?)style.Attribute("xfId"), old = ancestor.StyleMeaning(name), known = StyleMeaning(name), wanted = source.StyleMeaning(name);
                if (wanted == null || wanted == old || wanted == known) continue;
                if (known == null && old == null) ImportNamedStyle(source, index);
                else if (known != old) conflicts.Add(name);
                else if (source.Item("cellStyleXfs", index) is { } definition && Item("cellStyleXfs", (string?)StyleNamed(name)!.Attribute("xfId")) is { } current) {
                    current.ReplaceWith(ImportComponents(source, definition));
                    IsChanged = true;
                }
            }
            return conflicts;
        }

        private IEnumerable<XElement> NamedStyles() => _root?.Element(S + "cellStyles")?.Elements(S + "cellStyle") ?? Enumerable.Empty<XElement>();
        private XElement? StyleNamed(string name) => NamedStyles().FirstOrDefault(style => (string?)style.Attribute("name") == name);

        private string? StyleMeaning(string name) {
            if (StyleNamed(name) is not { } style || Item("cellStyleXfs", (string?)style.Attribute("xfId")) is not { } format) return null;
            return NumberFormat((string?)format.Attribute("numFmtId")) + "|" + string.Join("|", format.Elements().Select(Canonical)) + "|"
                + string.Join("|", Components.Select(component => Item(component.List, (string?)format.Attribute(component.Attribute)) is { } item ? Canonical(item) : string.Empty));
        }

        private IEnumerable<XElement> TableStyles() => _root?.Element(S + "tableStyles")?.Elements(S + "tableStyle") ?? Enumerable.Empty<XElement>();
        private string TableStyle(XElement style) => string.Join("|", style.Elements().Select(part => (string?)part.Attribute("type") + (string?)part.Attribute("size") + Differential((string?)part.Attribute("dxfId"))));

        private static string Text(int value) => value.ToString(CultureInfo.InvariantCulture);
    }
}
