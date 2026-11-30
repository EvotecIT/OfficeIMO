using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;
using static OfficeIMO.Word.OpenXml.WordXml;

namespace OfficeIMO.Word;

public partial class WordDocument {
    /// <summary>Repairs empty tables and rows and supplies the required content of empty cells.</summary>
    private Dictionary<OfficeXmlNode, List<OfficeXmlNode>> RepairEmptyTableStructure() {
        var tablesByRoot = new Dictionary<OfficeXmlNode, List<OfficeXmlNode>>();
        if (WordPackageView.For(this).Main is not { } main) return tablesByRoot;

        Repair(main);
        foreach (string relationship in new[] {
            WordPackageView.HeaderRelationshipType, WordPackageView.FooterRelationshipType,
            WordPackageView.FootnotesRelationshipType, WordPackageView.EndnotesRelationshipType
        }) {
            foreach (WordPartView part in main.Parts(relationship)) Repair(part);
        }
        return tablesByRoot;

        void Repair(WordPartView part) {
            OfficeXmlNode root = _ownedModel != null ? part.Root : part.RootIfLoaded;
            if (root.IsNone) return;
            int version = root.Tree?.Version ?? 0;
            tablesByRoot[root] = RepairEmptyTableStructure(root);
            if (root.Tree != null && version != root.Tree.Version) _ownedModel?.MarkChanged();
        }
    }

    private static List<OfficeXmlNode> RepairEmptyTableStructure(OfficeXmlNode root) {
        var tables = new List<OfficeXmlNode>();
        var cells = new List<OfficeXmlNode>();
        CollectTableStructure(root, tables, cells);
        if (tables.Count == 0 && cells.Count == 0) return tables;

        bool removed = false;
        for (int index = tables.Count - 1; index >= 0; index--) {
            OfficeXmlNode table = tables[index];
            if (HasOnlyRowsWithCells(table)) continue;
            foreach (OfficeXmlNode row in WordTableXml.Rows(table).ToArray()) {
                if (!ContainsOnlyProperties(row, "trPr", "tblPrEx")) continue;
                row.Remove();
                removed = true;
            }
            // A compatibility branch or producer extension may contain rows or cells outside the modeled structure.
            if (ContainsOnlyProperties(table, "tblPr", "tblGrid")) {
                table.Remove();
                removed = true;
            }
        }

        if (removed) {
            cells.Clear();
            tables.Clear();
            CollectTableStructure(root, tables, cells);
        }

        foreach (OfficeXmlNode cell in cells) {
            if (!HasCellContent(cell)) WordTableXml.AppendContent(cell, "p");
        }
        return tables;
    }

    private static bool ContainsOnlyProperties(OfficeXmlNode container, string first, string second) {
        foreach (OfficeXmlNode child in container.Children()) {
            if (!child.Is(W, first) && !child.Is(W, second)) return false;
        }
        return true;
    }

    private static bool HasOnlyRowsWithCells(OfficeXmlNode table) {
        bool hasRow = false;
        foreach (OfficeXmlNode child in table.Children()) {
            if (child.Is(W, "tr")) {
                if (child.WChild("tc").IsNone) return false;
                hasRow = true;
            } else if (child.NamespaceId != W || child.LocalName is not ("tblPr" or "tblGrid")) {
                return false;
            }
        }
        return hasRow;
    }

    private static bool HasCellContent(OfficeXmlNode cell) {
        foreach (OfficeXmlNode child in cell.Children()) {
            if (child.LocalName == "extLst") continue;
            if (child.NamespaceId != W || child.LocalName is not ("tcPr" or "bookmarkStart" or "bookmarkEnd" or "commentRangeStart" or "commentRangeEnd"))
                return true;
        }
        return false;
    }

    private static void CollectTableStructure(OfficeXmlNode root, List<OfficeXmlNode> tables, List<OfficeXmlNode>? cells = null) {
        foreach (OfficeXmlNode element in WordTableXml.WalkStructure(root)) {
            if (element.Is(W, "tbl")) tables.Add(element);
            else if (cells != null && element.Is(W, "tc")) cells.Add(element);
        }
    }
}
