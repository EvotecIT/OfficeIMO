using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;
using static OfficeIMO.Word.OpenXml.WordXml;

namespace OfficeIMO.Word {
    public partial class WordTable {
        private const int MaxTableLayoutStyleDepth = 256;

        /// <summary>Reads the named or default table style without materializing inherited properties in the source.</summary>
        private string? GetInheritedTableLayoutType() {
            OfficeXmlNode styles = WordPackageView.For(_document).Main?.FirstPart(WordPackageView.StylesRelationshipType)?.Root ?? default;
            var definitions = new Dictionary<string, OfficeXmlNode>(StringComparer.Ordinal);
            string? defaultStyleId = null;
            foreach (OfficeXmlNode style in styles.Children(W, "style")) {
                string? id = style.WAttr("styleId");
                if (style.WAttr("type") != "table" || string.IsNullOrWhiteSpace(id)) continue;
                if (!definitions.ContainsKey(id!)) definitions.Add(id!, style);
                if (defaultStyleId == null && style.WAttr("default") is "1" or "true" or "on") defaultStyleId = id;
            }
            string? styleId = this.PropertiesNode().WChild("tblStyle").WVal();
            if (string.IsNullOrWhiteSpace(styleId)) styleId = defaultStyleId;
            var visited = new HashSet<string>(StringComparer.Ordinal);
            while (!string.IsNullOrWhiteSpace(styleId) && visited.Add(styleId!)) {
                if (visited.Count > MaxTableLayoutStyleDepth) throw new InvalidDataException("The Word table style inheritance chain exceeds the supported depth.");
                // Word ignores child properties on the built-in Normal Table style.
                if (string.Equals(styleId, "TableNormal", StringComparison.Ordinal) ||
                    string.Equals(styleId, "NormalTable", StringComparison.Ordinal)) return null;
                if (!definitions.TryGetValue(styleId!, out OfficeXmlNode style)) return null;
                string? layout = style.WChild("tblPr").WChild("tblLayout").WAttr("type");
                if (layout != null) return layout;
                styleId = style.WChild("basedOn").WVal();
            }
            return null;
        }
    }
}
