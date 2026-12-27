namespace OfficeIMO.OpenDocument;

/// <summary>Finds the styles that give a cell of a drawing or presentation table its look.</summary>
internal static class OdfPresentationTableStyles {
    /// <summary>The cell's own style, or the one its row names, and then the one the table template has for its position, nearest first.</summary>
    internal static IEnumerable<OdfStyle> Resolve(OdfStyleRepository styles, XElement cell, string part = "content.xml", int row = -1, int column = -1) {
        XElement? owner = cell.Parent;
        var seen = new HashSet<XElement>();
        foreach (string? name in new[] {
            (string?)cell.Attribute(OdfNamespaces.Table + "style-name") ?? (string?)owner?.Attribute(OdfNamespaces.Table + "default-cell-style-name"),
            FindTemplateStyle(styles, cell, owner, row, column)
        }) {
            OdfStyle? style = name == null ? null : styles.FindInPart(OdfStyleFamily.TableCell, name, part);
            if (style == null) continue;
            foreach (OdfStyle inherited in styles.Resolve(style)) if (seen.Add(inherited.Element)) yield return inherited;
        }
    }

    /// <summary>The names of the template styles that a cell has at the places it stands for, which differ for a repeated row or cell.</summary>
    internal static IEnumerable<string> TemplateStyleNames(OdfStyleRepository styles, XElement cell) {
        XElement? owner = cell.Parent, table = owner?.Ancestors(OdfNamespaces.Table + "table").FirstOrDefault();
        if (table?.Attribute(OdfNamespaces.Table + "template-name") == null) return Array.Empty<string>();
        long row = styles.FindTablePosition(table, owner!, static container => OdfTableRowElements.Enumerate(container), "number-rows-repeated").Index;
        long column = styles.FindTablePosition(owner!, cell, static container => container.Elements().Where(IsCell), "number-columns-repeated").Index;
        return (from y in Places(row, OdsRepeatModel.Read(owner!, OdfNamespaces.Table + "number-rows-repeated"))
                from x in Places(column, OdsRepeatModel.Read(cell, OdfNamespaces.Table + "number-columns-repeated"))
                select FindTemplateStyle(styles, cell, owner, y, x)).OfType<string>().Distinct();

        // The first two after the start show both bands, and only the ends can have a style of their own.
        static IEnumerable<int> Places(long start, long count) =>
            new[] { 0L, 1L, 2L, count - 1L }.Where(offset => offset < count).Distinct().Select(offset => (int)Math.Min(int.MaxValue, start + offset));
    }

    private static string? FindTemplateStyle(OdfStyleRepository styles, XElement cell, XElement? owner, int row, int column) {
        XElement? table = owner?.Ancestors(OdfNamespaces.Table + "table").FirstOrDefault();
        if (table == null || (string?)table.Attribute(OdfNamespaces.Table + "template-name") is not { } name || styles.FindTableTemplate(name) is not { } template) return null;
        (long rowIndex, long rowCount) = styles.FindTablePosition(table, owner!, static container => OdfTableRowElements.Enumerate(container), "number-rows-repeated");
        (long columnIndex, long columnCount) = styles.FindTablePosition(owner!, cell, static container => container.Elements().Where(IsCell), "number-columns-repeated");
        // A repeated row or cell stands for several positions, and only the caller knows which one it reads.
        if (row >= 0) rowIndex = row;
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
}
