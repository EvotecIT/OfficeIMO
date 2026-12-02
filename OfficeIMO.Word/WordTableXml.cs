using OfficeIMO.OpenXml.Internal;
using static OfficeIMO.Word.OpenXml.WordXml;

namespace OfficeIMO.Word;

/// <summary>Reads logical rows and cells without searching nested tables or opaque markup.</summary>
internal static class WordTableXml {
    private const int MaximumContainerDepth = 128;

    internal static IEnumerable<OfficeXmlNode> Rows(OfficeXmlNode table) => LogicalChildren(table, "tr", 0);

    internal static IEnumerable<OfficeXmlNode> Cells(OfficeXmlNode row) => LogicalChildren(row, "tc", 0);

    internal static OfficeXmlNode CellAtIndex(OfficeXmlNode row, int columnIndex) {
        int remaining = columnIndex;
        foreach (OfficeXmlNode child in row.Children()) {
            if (!child.IsModelElement()) continue;
            if (child.Is(W, "tc")) {
                if (remaining-- == 0) return child;
            } else if (child.Is(W, "sdt") || child.Is(W, "customXml")) {
                return Cells(row).ElementAtOrDefault(columnIndex);
            }
        }
        return default;
    }

    internal static IEnumerable<OfficeXmlNode> CellsAfter(OfficeXmlNode anchor, int count) =>
        Cells(anchor.Parent.AncestorOrSelf(W, "tr")).SkipWhile(cell => cell != anchor).Skip(1).Take(count);

    internal static IEnumerable<OfficeXmlNode> CellsBelow(OfficeXmlNode anchor, int count) {
        OfficeXmlNode row = anchor.Parent.AncestorOrSelf(W, "tr");
        OfficeXmlNode table = row.Parent.AncestorOrSelf(W, "tbl");
        if (table.IsNone) yield break;

        int index = Cells(row).ToList().IndexOf(anchor);
        if (index < 0) yield break;
        foreach (OfficeXmlNode next in Rows(table).SkipWhile(candidate => candidate != row).Skip(1).Take(count)) {
            OfficeXmlNode cell = Cells(next).ElementAtOrDefault(index);
            if (cell.Exists) yield return cell;
        }
    }

    private static IEnumerable<OfficeXmlNode> LogicalChildren(OfficeXmlNode parent, string name, int depth) {
        foreach (OfficeXmlNode child in parent.Children()) {
            if (!child.IsModelElement()) continue;
            if (child.Is(W, name)) {
                yield return child;
                continue;
            }

            OfficeXmlNode container = child.Is(W, "sdt") ? child.WChild("sdtContent") : child.Is(W, "customXml") ? child : default;
            if (container.IsNone) continue;
            if (depth >= MaximumContainerDepth)
                throw new InvalidDataException($"Table row or cell containers exceed the supported limit of {MaximumContainerDepth} levels.");
            foreach (OfficeXmlNode item in LogicalChildren(container, name, depth + 1)) yield return item;
        }
    }

    internal static IEnumerable<OfficeXmlNode> WalkStructure(OfficeXmlNode root) {
        for (OfficeXmlNode node = root.FirstChild; node.Exists;) {
            OfficeXmlNode next = default;
            if (node.IsModelElement()) {
                if (node.Is(Mc, "AlternateContent")) {
                    next = WordAlternateContentResolver.SelectBranch(node).FirstChild;
                } else if (node.NamespaceId == W) {
                    yield return node;
                    if (node.LocalName is "body" or "footnote" or "endnote" or "tbl" or "tr" or "tc" or "tcPr" or
                        "sdt" or "sdtContent" or "customXml" or "ins" or "del" or "moveFrom" or "moveTo" or
                        "p" or "r" or "hyperlink" or "fldSimple" or "smartTag" or "dir" or "bdo" or "ruby" or "rubyBase" or "rt" or
                        "drawing" or "pict" or "object" or "txbxContent") {
                        next = node.FirstChild;
                    }
                } else if (IsWordContentContainer(node)) {
                    next = node.FirstChild;
                }
            }
            if (next.IsNone) {
                for (OfficeXmlNode up = node; up.Exists && up != root; up = up.Parent) {
                    if (up.Is(Mc, "Choice") || up.Is(Mc, "Fallback")) continue;
                    next = up.NextSibling;
                    if (next.Exists) break;
                }
            }
            node = next;
        }
    }

    // Drawings can carry a Word text story. Run-level Math and revision containers can carry drawings.
    private static bool IsWordContentContainer(OfficeXmlNode node) => node.NamespaceId switch {
        M => true,
        Wp => node.LocalName is "anchor" or "inline",
        A => node.LocalName is "graphic" or "graphicData",
        V => node.LocalName is "group" or "shape" or "rect" or "roundrect" or "oval" or
            "line" or "arc" or "curve" or "polyline" or "image" or "textbox",
        _ => node.NamespaceUri switch {
            Wps => node.LocalName is "wsp" or "txbx",
            Wpg => node.LocalName is "wgp" or "grpSp",
            Wpc => node.LocalName == "wpc",
            W14 => node.LocalName is "conflictIns" or "conflictDel",
            _ => false
        }
    };

    internal static int GridBefore(OfficeXmlNode row) => row.WChild("trPr").WChild("gridBefore").WInt32("val") ?? 0;

    internal static int GridAfter(OfficeXmlNode row) => row.WChild("trPr").WChild("gridAfter").WInt32("val") ?? 0;

    internal static int GridSpan(OfficeXmlNode cell) => Math.Max(1, cell.WChild("tcPr").WChild("gridSpan").WInt32("val") ?? 1);

    internal static int GridColumnCount(OfficeXmlNode row) =>
        GridBefore(row) + Cells(row).Sum(GridSpan) + GridAfter(row);

    internal static int DeclaredGridColumnCount(OfficeXmlNode table) => table.WChild("tblGrid").WElements("gridCol").Count();

    internal static (OfficeXmlNode Cell, int Column)? CellAtColumn(OfficeXmlNode row, int column) {
        int offset = GridBefore(row);
        if (column < offset) return null;
        foreach (OfficeXmlNode cell in Cells(row)) {
            int span = GridSpan(cell);
            if (column < offset + span) return (cell, offset);
            offset += span;
        }
        return null;
    }

    internal static bool ContinuesMerge(OfficeXmlNode cell, string name) {
        OfficeXmlNode merge = cell.WChild("tcPr").WChild(name);
        return merge.Exists && merge.WVal() is null or "continue";
    }

    internal static OfficeXmlNode InsertionAnchor(OfficeXmlNode table, OfficeXmlNode row, bool before) {
        OfficeXmlNode anchor = row;
        for (OfficeXmlNode parent = anchor.Parent; parent.Exists && parent != table; parent = parent.Parent) {
            if (parent.NamespaceId != W || parent.LocalName is not ("sdtContent" or "sdt" or "customXml")) break;
            OfficeXmlNode content = parent.Is(W, "sdt") ? parent.WChild("sdtContent") : parent;
            IEnumerable<OfficeXmlNode> siblings = Rows(content);
            OfficeXmlNode boundary = before ? siblings.FirstOrDefault() : siblings.LastOrDefault();
            if (boundary != row) break;
            anchor = parent;
        }
        return anchor;
    }

    internal static OfficeXmlNode TerminalExtension(OfficeXmlNode parent) {
        if (parent.LastChild.LocalName != "extLst") return default;
        OfficeXmlNode first = default;
        foreach (OfficeXmlNode child in parent.Children()) {
            if (child.LocalName != "extLst") first = default;
            else if (first.IsNone) first = child;
        }
        return first;
    }

    internal static OfficeXmlNode AppendContent(OfficeXmlNode parent, string name) =>
        parent.InsertBefore(parent.CreateElement(W, name), TerminalExtension(parent));
}
