namespace OfficeIMO.OpenDocument;

/// <summary>Finds the styles that give a cell of a drawing or presentation table its look.</summary>
internal static class OdfPresentationTableStyles {
    /// <summary>The cell's own style, or the one its row names, and then the one the table template has for its position, nearest first.</summary>
    internal static IEnumerable<OdfStyle> Resolve(OdfStyleRepository styles, XElement cell, string part = "content.xml", int column = -1) {
        XElement? row = cell.Parent;
        var seen = new HashSet<XElement>();
        foreach (string? name in new[] {
            (string?)cell.Attribute(OdfNamespaces.Table + "style-name") ?? (string?)row?.Attribute(OdfNamespaces.Table + "default-cell-style-name"),
            FindTemplateStyle(styles, cell, row, column)
        }) {
            OdfStyle? style = name == null ? null : styles.FindInPart(OdfStyleFamily.TableCell, name, part);
            if (style == null) continue;
            foreach (OdfStyle inherited in styles.Resolve(style)) if (seen.Add(inherited.Element)) yield return inherited;
        }
    }

    private static string? FindTemplateStyle(OdfStyleRepository styles, XElement cell, XElement? row, int column) {
        XElement? table = row?.Ancestors(OdfNamespaces.Table + "table").FirstOrDefault();
        if (table == null || (string?)table.Attribute(OdfNamespaces.Table + "template-name") is not { } name || styles.FindTableTemplate(name) is not { } template) return null;
        List<XElement> rows = OdfTableRowElements.Enumerate(table).ToList();
        long rowIndex = Position(rows, row!, "number-rows-repeated", out long rowCount);
        long columnIndex = Position(row!.Elements().Where(IsCell), cell, "number-columns-repeated", out long columnCount);
        if (column >= 0) columnIndex = column;
        // Office suites count bands from zero, so the first row below a header is an odd one.
        return (Uses("use-first-row-styles") && rowIndex == 0 ? Part("first-row") : null)
            ?? (Uses("use-last-row-styles") && rowIndex == rowCount - 1 ? Part("last-row") : null)
            ?? (Uses("use-first-column-styles") && columnIndex == 0 ? Part("first-column") : null)
            ?? (Uses("use-last-column-styles") && columnIndex == columnCount - 1 ? Part("last-column") : null)
            ?? (Uses("use-banding-rows-styles") ? Part(rowIndex % 2 == 1 ? "odd-rows" : "even-rows") : null)
            ?? (Uses("use-banding-columns-styles") ? Part(columnIndex % 2 == 1 ? "odd-columns" : "even-columns") : null)
            ?? Part("body");

        bool Uses(string flag) => (string?)table.Attribute(OdfNamespaces.Table + flag) is "true" or "1";
        // Older files name the styles of a template in the text namespace.
        string? Part(string part) => template.Element(OdfNamespaces.Table + part) is { } element
            ? (string?)element.Attribute(OdfNamespaces.Table + "style-name") ?? (string?)element.Attribute(OdfNamespaces.Text + "style-name") : null;
    }

    private static bool IsCell(XElement element) => element.Name == OdfNamespaces.Table + "table-cell" || element.Name == OdfNamespaces.Table + "covered-table-cell";

    private static long Position(IEnumerable<XElement> elements, XElement target, string repeat, out long count) {
        long position = 0;
        count = 0;
        foreach (XElement element in elements) {
            if (ReferenceEquals(element, target)) position = count;
            count += OdsRepeatModel.Read(element, OdfNamespaces.Table + repeat);
        }
        return position;
    }
}
