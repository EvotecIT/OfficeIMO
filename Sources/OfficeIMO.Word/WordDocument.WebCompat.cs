using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;
using static OfficeIMO.Word.OpenXml.WordXml;

namespace OfficeIMO.Word;

public partial class WordDocument {
    /// <summary>Normalizes table grid widths in the document body, headers, and footers for online viewers.</summary>
    /// <remarks>
    /// Saving applies the same normalization, to every eligible table in the document, only when the document changed
    /// and this instance created, merged or handed out a table for editing (reading <see cref="Tables"/> counts), or a
    /// table reached through an element view such as a text box was edited. A loaded document saved without changes
    /// keeps its tables, nested ones included, as stored.
    /// </remarks>
    public void NormalizeTablesForOnline() => NormalizeTablesForOnline(knownTables: null, force: true);

    private void NormalizeTablesForOnline(Dictionary<OfficeXmlNode, List<OfficeXmlNode>>? knownTables, bool force = false) {
        if (!force && !TableNormalizationRequired) return;
        try {
            if (WordPackageView.For(this).Main is not { } main) return;
            Normalize(main.Root, main.Root.WChild("body"));
            foreach (string story in new[] { WordPackageView.HeaderRelationshipType, WordPackageView.FooterRelationshipType }) {
                foreach (WordPartView part in main.Parts(story)) Normalize(part.Root, part.Root);
            }
        } catch { }

        void Normalize(OfficeXmlNode root, OfficeXmlNode content) {
            if (root.IsNone || content.IsNone) return;
            if (knownTables == null || !knownTables.TryGetValue(root, out List<OfficeXmlNode>? tables)) {
                tables = new List<OfficeXmlNode>();
                CollectTableStructure(content, tables);
            }
            int version = root.Tree?.Version ?? 0;
            foreach (OfficeXmlNode table in tables) {
                try {
                    if (!IsCanonicalDefaultTable(table)) new WordTable(this, table).NormalizeForOnline();
                } catch { }
            }
            if (root.Tree != null && root.Tree.Version != version) _ownedModel?.MarkChanged();
        }
    }

    /// <summary>
    /// Whether saving normalizes the tables: this instance created, merged or handed out tables for editing, or a table
    /// reached through an element view, such as a text box, was edited since it was loaded.
    /// </summary>
    internal bool TableNormalizationRequired {
        get {
            if (!_tableNormalizationRequired && _projectedTables != null &&
                _projectedTables.Select(ReadRetainedNode).Any(table => table.Tree is { } tree && tree.IsSubtreeChanged(table.Node))) {
                _tableNormalizationRequired = true;
            }
            return _tableNormalizationRequired;
        }
    }

    // Tables handed out through read-only views; reading them doesn't require normalization, editing them does. Each is
    // read through ReadRetainedNode, so an edit to a table that moved with its paragraph to another part still counts.
    private HashSet<OfficeXmlNode>? _projectedTables;

    internal void RememberProjectedTable(OfficeXmlNode table) {
        if (!_tableNormalizationRequired && table.Tree != null) (_projectedTables ??= new HashSet<OfficeXmlNode>()).Add(table);
    }

    internal void MarkTableNormalizationRequired() => _tableNormalizationRequired = true;

    private static bool IsCanonicalDefaultTable(OfficeXmlNode table) {
        if (table.Parent.Is(W, "tc") || WordTableXml.WalkStructure(table).Any(node =>
                node.NamespaceId == W && node.LocalName is "hMerge" or "gridSpan")) return false;

        OfficeXmlNode width = table.WChild("tblPr").WChild("tblW");
        if (width.WAttr("type") != "auto" || width.WAttr("w") != "0") return false;

        int columnCount = table.WChild("tr").WElements("tc").Count();
        if (columnCount == 0) return false;
        OfficeXmlNode grid = table.WChild("tblGrid");
        string? uniformWidth = grid.WChild("gridCol").WAttr("w");
        if (uniformWidth == null || grid.WElements("gridCol").Count() != columnCount ||
            grid.WElements("gridCol").Any(column => column.WAttr("w") != uniformWidth)) return false;

        foreach (OfficeXmlNode row in table.Children(W, "tr")) {
            int cellCount = 0;
            foreach (OfficeXmlNode cell in row.Children(W, "tc")) {
                cellCount++;
                OfficeXmlNode cellWidth = cell.WChild("tcPr").WChild("tcW");
                if (cellWidth.WAttr("type") != "dxa" || cellWidth.WAttr("w") != uniformWidth) return false;
            }
            if (cellCount != columnCount) return false;
        }
        return true;
    }
}
