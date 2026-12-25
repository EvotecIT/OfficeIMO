using OfficeIMO.Drawing;

namespace OfficeIMO.OpenDocument;

public sealed partial class OdpTableCell {
    private static readonly string[] Sides = { "left", "top", "right", "bottom" };

    /// <summary>Writes the fill and the borders of a cell, in the order left, top, right, bottom. Cells that look alike share a style.</summary>
    internal void SetAppearance(OfficeColor? fill, IReadOnlyList<OfficeBorderSide?> borders, Dictionary<string, string> styles) {
        string?[] sides = borders.Select(FormatBorder).ToArray();
        if (fill == null && sides.All(static side => side == null)) return;
        string? color = fill is not { } value ? null : value.A == 0 ? "transparent" : OdfColor.Format(OfficeColor.FromRgb(value.R, value.G, value.B));
        string key = color + "|" + string.Join("|", sides);
        EnsureMaterialized();
        if (!styles.TryGetValue(key, out string? name)) {
            OdfStyle style = _presentation.Styles.EnsureAutomaticStyle(_element, OdfNamespaces.Table + "style-name", OdfStyleFamily.TableCell, "ofCell");
            styles.Add(key, name = style.Name!);
            XName cell = OdfNamespaces.Style + "table-cell-properties";
            if (color != null) {
                // LibreOffice and PowerPoint read the fill of a presentation cell from this extension, other programs from the standard property.
                XName graphic = OdfNamespaces.LoExt + "graphic-properties";
                style.SetProperty(graphic, OdfNamespaces.Draw + "fill", color == "transparent" ? "none" : "solid");
                if (color != "transparent") style.SetProperty(graphic, OdfNamespaces.Draw + "fill-color", color);
                style.SetProperty(cell, OdfNamespaces.Fo + "background-color", color);
            }
            for (int side = 0; side < sides.Length; side++) if (sides[side] != null) {
                style.SetProperty(cell, OdfNamespaces.Fo + "border-" + Sides[side], sides[side]);
                style.SetProperty(OdfNamespaces.Style + "paragraph-properties", OdfNamespaces.Fo + "border-" + Sides[side], sides[side]);
            }
        }
        _element.SetAttributeValue(OdfNamespaces.Table + "style-name", name);
        Dirty();
    }

    /// <summary>Reads the fill, transparent for none, and the borders, in the order left, top, right, bottom. A border without a width is hidden.</summary>
    internal (OfficeColor? Fill, OfficeBorderSide?[] Borders) ReadAppearance() {
        XElement? style = (string?)_element.Attribute(OdfNamespaces.Table + "style-name") is { } name
            ? _presentation.Styles.Find(OdfStyleFamily.TableCell, name)?.Element : null;
        if (style == null) return (null, new OfficeBorderSide?[4]);
        string? fill = null;
        foreach (XElement graphic in style.Elements().Where(static element => element.Name.LocalName == "graphic-properties"))
            fill ??= (string?)graphic.Attribute(OdfNamespaces.Draw + "fill") switch {
                "none" => "transparent",
                "solid" => (string?)graphic.Attribute(OdfNamespaces.Draw + "fill-color"),
                _ => null
            };
        fill ??= (string?)style.Element(OdfNamespaces.Style + "table-cell-properties")?.Attribute(OdfNamespaces.Fo + "background-color");
        return (fill == "transparent" ? OfficeColor.Transparent : OdfColor.TryParse(fill, out OdfColor color) ? OfficeColor.Parse(color.ToString()) : null,
            Sides.Select(side => ParseBorder(ReadBorder(style, side))).ToArray());
    }

    /// <summary>Whether a style holds nothing that <see cref="ReadAppearance"/> leaves out.</summary>
    internal static bool IsReadableStyle(XElement style) => style.Attribute(OdfNamespaces.Style + "parent-style-name") == null && style.Elements().All(static properties =>
        !properties.HasElements && properties.Attributes().All(attribute => attribute.IsNamespaceDeclaration ||
            properties.Name.LocalName is "table-cell-properties" or "paragraph-properties" && attribute.Name.Namespace == OdfNamespaces.Fo && attribute.Name.LocalName.StartsWith("border", StringComparison.Ordinal) && ParseBorder(attribute.Value) != null ||
            properties.Name == OdfNamespaces.Style + "table-cell-properties" && attribute.Name == OdfNamespaces.Fo + "background-color" && (attribute.Value == "transparent" || OdfColor.TryParse(attribute.Value, out _)) ||
            properties.Name.LocalName == "graphic-properties" && attribute.Name == OdfNamespaces.Draw + "fill" && attribute.Value is "none" or "solid" ||
            properties.Name.LocalName == "graphic-properties" && attribute.Name == OdfNamespaces.Draw + "fill-color" && OdfColor.TryParse(attribute.Value, out _)));

    private static string? ReadBorder(XElement style, string side) {
        foreach (string properties in new[] { "table-cell-properties", "paragraph-properties" })
            if (style.Element(OdfNamespaces.Style + properties) is { } element &&
                ((string?)element.Attribute(OdfNamespaces.Fo + "border-" + side) ?? (string?)element.Attribute(OdfNamespaces.Fo + "border")) is { } border) return border;
        return null;
    }

    private static string? FormatBorder(OfficeBorderSide? border) {
        if (border is not { } side) return null;
        if (side.Width.ToPoints() <= 0 || side.Color.A == 0) return "none";
        string line = side.LineKind == OfficeBorderLineKind.Double ? "double" : side.DashStyle switch {
            OfficeStrokeDashStyle.Solid => "solid",
            OfficeStrokeDashStyle.Dot => "dotted",
            _ => "dashed"
        };
        // The width of a double line covers both strokes and the space between them.
        OfficeLength width = side.LineKind == OfficeBorderLineKind.Double ? side.Width + side.DoubleLineSeparation : side.Width;
        return OdfLength.Format(width) + " " + line + " " + OdfColor.Format(OfficeColor.FromRgb(side.Color.R, side.Color.G, side.Color.B));
    }

    private static OfficeBorderSide? ParseBorder(string? value) {
        if (value == null) return null;
        if (value is "none" or "hidden") return new OfficeBorderSide(OfficeColor.Transparent, OfficeLength.Zero);
        OfficeLength? width = null;
        OfficeColor? color = null;
        OfficeStrokeDashStyle? dash = null;
        bool twice = false;
        foreach (string part in value.Split(new[] { ' ' }, StringSplitOptions.RemoveEmptyEntries)) {
            if (part is "solid" or "dashed" or "dotted")
                dash = part == "solid" ? OfficeStrokeDashStyle.Solid : part == "dotted" ? OfficeStrokeDashStyle.Dot : OfficeStrokeDashStyle.Dash;
            else if (part == "double") {
                twice = true;
                dash = OfficeStrokeDashStyle.Solid;
            } else if (OdfColor.TryParse(part, out OdfColor parsed)) color = OfficeColor.Parse(parsed.ToString());
            else if (char.IsDigit(part[0]) || part[0] == '.') width = OdfLength.ParseOfficeLength(part);
        }
        if (width is not { } length || length.ToPoints() is <= 0 or > 100 || color is not { } ink || dash is not { } style) return null;
        double points = length.ToPoints();
        return twice ? new OfficeBorderSide(ink, OfficeLength.Points(points / 3D), style, OfficeBorderLineKind.Double, OfficeLength.Points(2D * points / 3D))
            : new OfficeBorderSide(ink, length, style);
    }
}
