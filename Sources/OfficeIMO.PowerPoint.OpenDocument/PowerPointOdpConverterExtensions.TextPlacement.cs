using OfficeIMO.Drawing;
using OfficeIMO.OpenDocument;
using OfficeIMO.PowerPoint;
using System.Globalization;
using System.Xml.Linq;

namespace OfficeIMO.PowerPoint.OpenDocument;

public static partial class PowerPointOdpConverterExtensions {
    /// <summary>Keeps text in the middle or at the bottom of its box, and away from its edges.</summary>
    private static void CopyTextPlacement(PowerPointTextBox source, OdpShape target) {
        target.TextVerticalAlignment = PowerPointEffectiveRunStyleResolver.ResolveBodyAttribute(source, "anchor") switch {
            "ctr" => OdfTextAreaVerticalAlignment.Middle,
            "b" => OdfTextAreaVerticalAlignment.Bottom,
            _ => OdfTextAreaVerticalAlignment.Top
        };
        // A text box that names no margins has PowerPoint's own.
        target.TextPadding = new OfficeInsets(Margin("lIns", 7.2), Margin("tIns", 3.6), Margin("rIns", 7.2), Margin("bIns", 3.6));

        OfficeLength Margin(string attribute, double standard) =>
            int.TryParse(PowerPointEffectiveRunStyleResolver.ResolveBodyAttribute(source, attribute), NumberStyles.Integer, CultureInfo.InvariantCulture, out int emus)
                ? OfficeLength.Emus(Math.Max(0, emus)) : OfficeLength.Points(standard);
    }

    private static void CopyTextPlacement(OdpShape source, PowerPointTextBox target) {
        switch (source.ReadGraphicProperty(OdfNamespaces.Draw + "textarea-vertical-align")) {
            case "top": target.TextVerticalAlignment = OfficeTextVerticalAlignment.Top; break;
            case "middle": target.TextVerticalAlignment = OfficeTextVerticalAlignment.Center; break;
            case "bottom": target.TextVerticalAlignment = OfficeTextVerticalAlignment.Bottom; break;
        }
        if (Margin("padding-left") is { } left) target.TextMarginLeft = left;
        if (Margin("padding-top") is { } top) target.TextMarginTop = top;
        if (Margin("padding-right") is { } right) target.TextMarginRight = right;
        if (Margin("padding-bottom") is { } bottom) target.TextMarginBottom = bottom;

        OfficeLength? Margin(string attribute) =>
            TryReadOdpPadding(source.ReadGraphicProperty(OdfNamespaces.Fo + attribute, OdfNamespaces.Fo + "padding"), out OfficeLength margin) ? margin : null;
    }

    /// <summary>Shows text without a color of its own in white on a dark cell, as LibreOffice does.</summary>
    private static void LightenOdpCellText(OdpDocument document, OdpTableCell source, PowerPointTableCell target) {
        if (target.FillColor is not { } fill || fill.A == 0 || 0.299 * fill.R + 0.587 * fill.G + 0.114 * fill.B >= 150D) return;
        List<OdpParagraph> paragraphs = ReadOdpParagraphs(document, source.Element);
        for (int index = 0; index < Math.Min(paragraphs.Count, target.Paragraphs.Count); index++) {
            if (!OdfTextStyleResolver.HasAutomaticColor(OdfTextStyleResolver.Resolve(document.Styles, paragraphs[index].Element, source.Element))) continue;
            foreach (PowerPointTextRun run in target.Paragraphs[index].Runs) if (run.Color == null || run.Color == paragraphs[index].Color) run.Color = OfficeColor.White;
        }
    }

    private static bool IsCellPadding(OfficeLength padding) => padding.ToPoints() is >= 0 and <= 1584;

    private static bool IsMappedOdpTextPlacement(XAttribute attribute) =>
        attribute.Name == OdfNamespaces.Draw + "textarea-vertical-align" ? attribute.Value is "top" or "middle" or "bottom"
        : attribute.Name.Namespace == OdfNamespaces.Fo && attribute.Name.LocalName is "padding" or "padding-left" or "padding-top" or "padding-right" or "padding-bottom" &&
            TryReadOdpPadding(attribute.Value, out _);

    private static bool TryReadOdpPadding(string? value, out OfficeLength margin) {
        margin = OdfLength.ParseOfficeLength(value) ?? default;
        return margin.ToPoints() is >= 0 and <= 1584 && OdfLength.ParseOfficeLength(value) != null;
    }

    private static void CopyOdpCellAppearance(OdpTableCell source, PowerPointTableCell target, PowerPointTable table, int column) {
        (OfficeColor? fill, OfficeBorderSide?[] borders, OfficeLength?[] padding, string? vertical) = source.ReadAppearance(column);
        if (padding[0] is { } left && IsCellPadding(left)) target.PaddingLeft = left;
        if (padding[1] is { } top && IsCellPadding(top)) target.PaddingTop = top;
        if (padding[2] is { } right && IsCellPadding(right)) target.PaddingRight = right;
        if (padding[3] is { } bottom && IsCellPadding(bottom)) target.PaddingBottom = bottom;
        if (vertical is "middle" or "bottom") target.VerticalAlignment = vertical == "middle" ? OfficeTextVerticalAlignment.Center : OfficeTextVerticalAlignment.Bottom;
        if (fill is { } color) {
            // The text of a header or band of PowerPoint's own style is not made for this fill.
            if (table.FirstRow) table.FirstRow = false;
            if (table.BandedRows) table.BandedRows = false;
            if (color.A == 0) target.NoFill = true;
            else target.FillColor = color;
        }
        for (int side = 0; side < borders.Length; side++) {
            if (borders[side] is not { } border) continue;
            PowerPointTableCellBorders edge = side switch {
                0 => PowerPointTableCellBorders.Left,
                1 => PowerPointTableCellBorders.Top,
                2 => PowerPointTableCellBorders.Right,
                _ => PowerPointTableCellBorders.Bottom
            };
            if (border.Width.ToPoints() <= 0) target.HideBorders(edge);
            else if (border.LineKind == OfficeBorderLineKind.Double) {
                target.SetBorders(edge, border.Color, border.Width + border.DoubleLineSeparation, OfficeStrokeDashStyle.Solid);
                target.Element.Child(Drawing, "tcPr").Child(Drawing, side switch { 0 => "lnL", 1 => "lnT", 2 => "lnR", _ => "lnB" }).SetAttribute("cmpd", "dbl");
            } else target.SetBorders(edge, border.Color, border.Width, border.DashStyle);
        }
    }
}
