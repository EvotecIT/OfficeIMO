using OfficeIMO.Drawing;

namespace OfficeIMO.OpenDocument;

public sealed partial class OdpTableCell {
    /// <summary>Writes the fill, the borders and the margins of a cell, in the order left, top, right, bottom. Cells that look alike share a style.</summary>
    internal void SetAppearance(OfficeColor? fill, IReadOnlyList<OfficeBorderSide?> borders, Dictionary<string, string> styles, IReadOnlyList<OfficeLength?>? padding = null) {
        string?[] sides = borders.Select(OdfBorder.Format).ToArray();
        string?[] margins = OdfBorder.Sides.Select((_, side) => padding?[side] is { } margin ? OdfLength.From(margin).ToString() : null).ToArray();
        if (fill == null && sides.Concat(margins).All(static side => side == null)) return;
        string? color = fill is not { } value ? null : value.A == 0 ? "transparent" : OdfColor.Format(OfficeColor.FromRgb(value.R, value.G, value.B));
        string key = color + "|" + string.Join("|", sides) + "|" + string.Join("|", margins);
        EnsureMaterialized();
        if (!styles.TryGetValue(key, out string? name)) {
            OdfStyle style = _presentation.Styles.EnsureAutomaticStyle(_element, OdfNamespaces.Table + "style-name", OdfStyleFamily.TableCell, "ofCell");
            styles.Add(key, name = style.Name!);
            XName cell = OdfNamespaces.Style + "table-cell-properties";
            // LibreOffice and PowerPoint read the fill of a presentation cell from this extension, other programs from the standard property.
            // Both read the margins from the standard properties, and PowerPoint only from there.
            XName graphic = OdfNamespaces.LoExt + "graphic-properties";
            if (color != null) {
                style.SetProperty(graphic, OdfNamespaces.Draw + "fill", color == "transparent" ? "none" : "solid");
                if (color != "transparent") style.SetProperty(graphic, OdfNamespaces.Draw + "fill-color", color);
                style.SetProperty(cell, OdfNamespaces.Fo + "background-color", color);
            }
            for (int side = 0; side < margins.Length; side++)
                if (margins[side] != null) style.SetProperty(cell, OdfNamespaces.Fo + "padding-" + OdfBorder.Sides[side], margins[side]);
            for (int side = 0; side < sides.Length; side++) if (sides[side] != null) {
                style.SetProperty(cell, OdfNamespaces.Fo + "border-" + OdfBorder.Sides[side], sides[side]);
                style.SetProperty(OdfNamespaces.Style + "paragraph-properties", OdfNamespaces.Fo + "border-" + OdfBorder.Sides[side], sides[side]);
            }
        }
        _element.SetAttributeValue(OdfNamespaces.Table + "style-name", name);
        Dirty();
    }

    /// <summary>Reads the fill, transparent for none, and the borders, in the order left, top, right, bottom. A border without a width is hidden.</summary>
    internal (OfficeColor? Fill, OfficeBorderSide?[] Borders, OfficeLength?[] Padding, string? VerticalAlignment) ReadAppearance(int row = -1, int column = -1) {
        XElement[] styles = OdfPresentationTableStyles.Resolve(_presentation.Styles, _element, row: row, column: column).Select(static style => style.Element).ToArray();
        // A cell that names only a color keeps the kind of fill from its template, which is solid when nothing says otherwise.
        // A standard background in a nearer style than any of these is the fill.
        string? kind = Graphic(OdfNamespaces.Draw + "fill"), fill = null;
        foreach (XElement style in styles) {
            string? background = (string?)style.Element(OdfNamespaces.Style + "table-cell-properties")?.Attribute(OdfNamespaces.Fo + "background-color");
            if (kind == "none" && OwnGraphic(style, OdfNamespaces.Draw + "fill") != null) fill = "transparent";
            else fill = (kind is null or "solid" ? OwnGraphic(style, OdfNamespaces.Draw + "fill-color") : null) ?? background;
            if (fill != null) break;
        }
        return (fill == "transparent" ? OfficeColor.Transparent : OdfColor.TryParse(fill, out OdfColor color) ? OfficeColor.Parse(color.ToString()) : null,
            OdfBorder.Sides.Select(side => styles.Select(style => ReadBorder(style, side)).FirstOrDefault(static border => border != null)).ToArray(),
            OdfBorder.Sides.Select(side => OdfLength.ParseOfficeLength(styles.Select(style => ReadPadding(style, side)).FirstOrDefault(static padding => padding != null))).ToArray(),
            Graphic(OdfNamespaces.Draw + "textarea-vertical-align"));

        // The nearest style that states one of the names decides.
        string? Graphic(params XName[] names) => styles.Select(style => names.Select(name => OwnGraphic(style, name)).FirstOrDefault(static value => value != null))
            .FirstOrDefault(static value => value != null);
    }

    // PowerPoint states the margins of a cell in the standard properties. Other files have them in the extension.
    private static string? ReadPadding(XElement style, string side) {
        XElement? cell = style.Element(OdfNamespaces.Style + "table-cell-properties");
        return (string?)cell?.Attribute(OdfNamespaces.Fo + ("padding-" + side)) ?? (string?)cell?.Attribute(OdfNamespaces.Fo + "padding") ??
            OwnGraphic(style, OdfNamespaces.Fo + ("padding-" + side)) ?? OwnGraphic(style, OdfNamespaces.Fo + "padding");
    }

    private static string? OwnGraphic(XElement style, XName name) =>
        GraphicProperties(style).Select(properties => (string?)properties.Attribute(name)).FirstOrDefault(static value => value != null);

    private static IEnumerable<XElement> GraphicProperties(XElement style) => style.Elements().Where(static element => element.Name.LocalName == "graphic-properties");

    /// <summary>The largest padding, in points, that a PowerPoint cell takes.</summary>
    internal const double MaximumCellPadding = 1584D;

    /// <summary>Whether a style, without its parents, holds nothing that <see cref="ReadAppearance"/> leaves out.</summary>
    internal static bool IsReadableStyle(XElement style) => style.Elements().All(static properties =>
        !properties.HasElements && properties.Attributes().All(attribute => attribute.IsNamespaceDeclaration ||
            properties.Name.LocalName is "table-cell-properties" or "paragraph-properties" && attribute.Name.Namespace == OdfNamespaces.Fo && attribute.Name.LocalName.StartsWith("border", StringComparison.Ordinal) && OdfBorder.Parse(attribute.Value) != null ||
            properties.Name == OdfNamespaces.Style + "table-cell-properties" && attribute.Name == OdfNamespaces.Fo + "background-color" && (attribute.Value == "transparent" || OdfColor.TryParse(attribute.Value, out _)) ||
            properties.Name.LocalName == "graphic-properties" && attribute.Name == OdfNamespaces.Draw + "fill" && attribute.Value is "none" or "solid" ||
            properties.Name == OdfNamespaces.Style + "table-cell-properties" && IsReadablePadding(attribute) ||
            properties.Name.LocalName == "graphic-properties" && (IsReadablePadding(attribute) ||
                attribute.Name == OdfNamespaces.Draw + "textarea-vertical-align" && attribute.Value is "top" or "middle" or "bottom") ||
            properties.Name.LocalName == "graphic-properties" && attribute.Name == OdfNamespaces.Draw + "fill-color" && OdfColor.TryParse(attribute.Value, out _)));

    private static bool IsReadablePadding(XAttribute attribute) => attribute.Name.Namespace == OdfNamespaces.Fo &&
        attribute.Name.LocalName.StartsWith("padding", StringComparison.Ordinal) &&
        OdfLength.ParseOfficeLength(attribute.Value) is { } padding && padding.ToPoints() is >= 0 and <= MaximumCellPadding;

    private static OfficeBorderSide? ReadBorder(XElement style, string side) =>
        OdfBorder.Read(style.Element(OdfNamespaces.Style + "table-cell-properties"), side) ?? OdfBorder.Read(style.Element(OdfNamespaces.Style + "paragraph-properties"), side);
}
