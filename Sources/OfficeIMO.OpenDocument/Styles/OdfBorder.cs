using OfficeIMO.Drawing;

namespace OfficeIMO.OpenDocument;

/// <summary>Reads and writes the <c>fo:border</c> notation of cells and paragraphs.</summary>
internal static class OdfBorder {
    internal static readonly IReadOnlyList<string> Sides = new[] { "left", "top", "right", "bottom" };

    internal static string? Format(OfficeBorderSide? border) {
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

    /// <summary>Reads a border. One without a width is hidden, and null stands for a value that says nothing.</summary>
    internal static OfficeBorderSide? Parse(string? value) {
        if (value == null) return null;
        if (value is "none" or "hidden") return new OfficeBorderSide(OfficeColor.Transparent, OfficeLength.Zero);
        OfficeLength? width = null;
        OfficeColor? color = null;
        OfficeStrokeDashStyle? dash = null;
        bool twice = false;
        foreach (string part in value.Split(new[] { ' ' }, StringSplitOptions.RemoveEmptyEntries)) {
            if (part is "none" or "hidden") return new OfficeBorderSide(OfficeColor.Transparent, OfficeLength.Zero);
            if (part is "solid" or "groove" or "ridge" or "inset" or "outset") dash = OfficeStrokeDashStyle.Solid;
            else if (part is "dashed" or "fine-dashed") dash = OfficeStrokeDashStyle.Dash;
            else if (part is "dotted") dash = OfficeStrokeDashStyle.Dot;
            else if (part is "dash-dot") dash = OfficeStrokeDashStyle.DashDot;
            else if (part is "dash-dot-dot") dash = OfficeStrokeDashStyle.DashDotDot;
            else if (part is "double" or "double-thin") {
                twice = true;
                dash = OfficeStrokeDashStyle.Solid;
            } else if (OdfColor.TryParse(part, out OdfColor parsed)) color = (OfficeColor)parsed;
            else if (char.IsDigit(part[0]) || part[0] == '.') width = OdfLength.ReadPoints(part) is double stated && stated < 1000D ? OfficeLength.Points(stated) : null;
        }
        if (width is not { } length || length.ToPoints() is <= 0 or > 100 || dash is not { } style) return null;
        double points = length.ToPoints();
        OfficeColor ink = color ?? OfficeColor.Black;
        return twice ? new OfficeBorderSide(ink, OfficeLength.Points(points / 3D), style, OfficeBorderLineKind.Double, OfficeLength.Points(2D * points / 3D))
            : new OfficeBorderSide(ink, length, style);
    }

    /// <summary>The border of one side of a style, from its own property or the one for all sides.</summary>
    internal static OfficeBorderSide? Read(XElement? properties, string side) =>
        Parse((string?)properties?.Attribute(OdfNamespaces.Fo + "border-" + side) ?? (string?)properties?.Attribute(OdfNamespaces.Fo + "border"));
}
