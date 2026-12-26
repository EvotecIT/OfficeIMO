namespace OfficeIMO.Rtf;

/// <summary>Elements that refer to the document colour table. Public members expose <see cref="OfficeColor"/>; the table index is
/// the stored RTF form, and colours set through the public members get an index when the document binds them.</summary>
internal interface IRtfColorElement {
    void BindColors(RtfDocument document);
}

internal static class RtfColorSlot {
    /// <summary>The colour an element exposes: the table entry for a stored index, otherwise a colour set but not yet bound.</summary>
    internal static OfficeColor? Get(RtfDocument? owner, int? index, OfficeColor? pending) =>
        index.HasValue ? owner?.ResolveColor(index.Value) ?? pending : pending;

    /// <summary>The stored index after binding: a set colour gets the matching or a new table entry.</summary>
    internal static int? Bind(RtfDocument document, int? index, OfficeColor? pending) =>
        index.HasValue || !pending.HasValue ? index : document.ColorIndexFor(pending.Value);
}

public sealed partial class RtfDocument {
    /// <summary>The colour of a one-based table index, or null for the automatic colour (index 0) and missing entries.</summary>
    internal OfficeColor? ResolveColor(int colorIndex) =>
        GetColor(colorIndex) is RtfColor color ? OfficeColor.FromRgb(color.Red, color.Green, color.Blue) : null;

    /// <summary>The one-based index of a plain table entry with this colour, adding one when the table has none.</summary>
    internal int ColorIndexFor(OfficeColor color) {
        // The RTF palette stores RGB. Resolve authored roles once, when they enter that palette.
        if (color.IsThemeRole) color = color.Resolve(_colorTheme);
        int index = _colors.FindIndex(item => !item.IsAutomatic && item.ThemeColor == null && item.Tint == null && item.Shade == null &&
            item.Red == color.R && item.Green == color.G && item.Blue == color.B);
        if (index >= 0) return index + 1;
        _colors.Add(new RtfColor(color.R, color.G, color.B));
        return _colors.Count;
    }

    /// <summary>Gives every colour reference in the document an owner and a table index.</summary>
    internal void BindColors() {
        foreach (IRtfColorElement style in _styles) style.BindColors(this);
        foreach (RtfListLevel level in EnumerateListLevels()) ((IRtfColorElement)level.MarkerFormat).BindColors(this);
        foreach (IRtfColorElement border in PageBorderElements()) border.BindColors(this);
        foreach (IRtfColorElement element in Writing.RtfDocumentWriter.EnumerateColorElements(this)) element.BindColors(this);
    }

    internal IEnumerable<RtfListLevel> EnumerateListLevels() => _listDefinitions.SelectMany(definition => definition.Levels)
        .Concat(_listOverrides.SelectMany(item => item.LevelOverrides).Where(item => item.Formatting != null).Select(item => item.Formatting!));

    private IEnumerable<IRtfColorElement> PageBorderElements() {
        foreach (RtfPageSetup setup in new[] { PageSetup }.Concat(_sections.Select(section => section.PageSetup))) {
            RtfPageBorders borders = setup.PageBorders;
            yield return borders.Top;
            yield return borders.Bottom;
            yield return borders.Left;
            yield return borders.Right;
        }
    }
}
