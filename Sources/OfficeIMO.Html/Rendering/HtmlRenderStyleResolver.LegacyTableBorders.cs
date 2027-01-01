using AngleSharp.Dom;
using OfficeIMO.Drawing;

namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderStyleResolver {
    private readonly Dictionary<IElement, LegacyTableBorders> _legacyTableBorders = new();

    /// <summary>
    /// Gives tables, their groups and their cells the lines of the border, frame, rules and bordercolor attributes,
    /// as the HTML Standard maps them to CSS. Every authored part of a border wins over them.
    /// </summary>
    private void ApplyLegacyTableBorders(IElement element, string tag, HtmlComputedStyle computed, HtmlRenderBoxStyle? parent, HtmlRenderBoxStyle style) {
        if (tag is not ("table" or "td" or "th" or "tr" or "thead" or "tbody" or "tfoot" or "colgroup")
            || FindLegacyTableBorders(element) is not { HasLines: true } legacy) return;
        if (tag != "table" && tag != "colgroup" && parent != null) {
            // The color comes down from the table through its rows, unless it is only the text color there.
            style.Borders = new HtmlRenderBorderEdges(
                InheritColor("border-top", style.Borders.Top, parent.Borders.Top),
                InheritColor("border-right", style.Borders.Right, parent.Borders.Right),
                InheritColor("border-bottom", style.Borders.Bottom, parent.Borders.Bottom),
                InheritColor("border-left", style.Borders.Left, parent.Borders.Left));
        } else if (tag == "table" && legacy.Color is { } color) {
            style.Borders = new HtmlRenderBorderEdges(
                IsColorAuthored("border-top") ? style.Borders.Top : style.Borders.Top.WithColor(color),
                IsColorAuthored("border-right") ? style.Borders.Right : style.Borders.Right.WithColor(color),
                IsColorAuthored("border-bottom") ? style.Borders.Bottom : style.Borders.Bottom.WithColor(color),
                IsColorAuthored("border-left") ? style.Borders.Left : style.Borders.Left.WithColor(color));
        }

        string cellLine = legacy.Color.HasValue ? "solid" : "inset";
        switch (tag) {
            case "table":
                switch (legacy.Frame) {
                    case "": Apply(legacy.Width > 0D ? legacy.Color.HasValue ? "solid" : "outset" : legacy.Rules.Length > 0 ? "hidden" : "none", legacy.HasWidth ? legacy.Width : 3D); break;
                    default: ApplyFrame(legacy.Frame); break;
                }
                break;
            case "td" or "th":
                switch (legacy.Rules) {
                    case "": if (legacy.Width > 0D) Apply(cellLine, 1D); break;
                    case "all": Apply("solid", 1D); break;
                    case "rows": ApplySides("solid", "none", "solid", "none"); break;
                    case "cols": ApplySides("none", "solid", "none", "solid"); break;
                }
                break;
            case "thead" or "tbody" or "tfoot":
                if (legacy.Rules == "groups") ApplySides("solid", "none", "solid", "none");
                break;
            case "colgroup":
                if (legacy.Rules == "groups") ApplySides("none", "solid", "none", "solid");
                break;
        }

        void ApplyFrame(string frame) => ApplySides(
            frame is "above" or "hsides" or "box" or "border" ? "solid" : "hidden",
            frame is "rhs" or "vsides" or "box" or "border" ? "solid" : "hidden",
            frame is "below" or "hsides" or "box" or "border" ? "solid" : "hidden",
            frame is "lhs" or "vsides" or "box" or "border" ? "solid" : "hidden");

        void Apply(string line, double width) => ApplyLines(line, line, line, line, width);
        void ApplySides(string top, string right, string bottom, string left) => ApplyLines(top, right, bottom, left, 1D);

        void ApplyLines(string top, string right, string bottom, string left, double width) {
            style.Borders = new HtmlRenderBorderEdges(
                Side("border-top", style.Borders.Top, top, width),
                Side("border-right", style.Borders.Right, right, width),
                Side("border-bottom", style.Borders.Bottom, bottom, width),
                Side("border-left", style.Borders.Left, left, width));
            style.BorderDeclared = true;
        }

        HtmlRenderBorderSide Side(string side, HtmlRenderBorderSide current, string line, double width) =>
            ResolveDefaultBorderSide(computed, side, current, width, current.Color, line);

        HtmlRenderBorderSide InheritColor(string side, HtmlRenderBorderSide own, HtmlRenderBorderSide above) =>
            own.Color == above.Color || IsColorAuthored(side) || above.Color == parent!.Color && !NamesBorderColor(element, legacy, side)
                ? own : own.WithColor(above.Color);

        bool IsColorAuthored(string side) => HasAuthoredValue(computed, "border") || HasAuthoredValue(computed, "border-color")
            || HasAuthoredValue(computed, side) || HasAuthoredValue(computed, side + "-color");
    }

    /// <summary>Whether the nearest row, row group or table that sets a border color names one, and not just uses its text color.</summary>
    private bool NamesBorderColor(IElement element, LegacyTableBorders legacy, string side) {
        for (IElement? part = element.ParentElement; part != null; part = part.ParentElement) {
            if (_computedStyles.Elements.TryGetValue(part, out HtmlComputedStyle? computed)) {
                foreach (string property in new[] { side + "-color", "border-color", side, "border" }) {
                    if (!HasAuthoredValue(computed, property)) continue;
                    string color = computed.GetValue(property);
                    if (!property.EndsWith("-color", StringComparison.Ordinal)) HtmlCssBoxStrokeParser.TryParseBorderComponents(color, out _, out _, out color);
                    return color.Length > 0 && !color.Trim().Equals("currentcolor", StringComparison.OrdinalIgnoreCase);
                }
            }
            if (part.LocalName == "table") return legacy.Color.HasValue;
        }
        return false;
    }

    private LegacyTableBorders? FindLegacyTableBorders(IElement element) {
        // A cell is at most three steps below its table: row, row group and table.
        IElement? table = element;
        for (int step = 0; table != null && step < 3 && table.LocalName != "table"; step++) table = table.ParentElement;
        if (table?.LocalName != "table") return null;
        if (!_legacyTableBorders.TryGetValue(table, out LegacyTableBorders? legacy)) {
            legacy = new LegacyTableBorders(table);
            _legacyTableBorders.Add(table, legacy);
        }
        return legacy;
    }

    /// <summary>The border attributes of one table.</summary>
    private sealed class LegacyTableBorders {
        internal LegacyTableBorders(IElement table) {
            HasWidth = table.GetAttribute("border") != null;
            if (table.GetAttribute("border") is string border)
                Width = HtmlLegacyAttributes.TryPixels(border, out double width) ? width : 1D;
            Rules = Keyword(table.GetAttribute("rules"), "none", "groups", "rows", "cols", "all");
            Frame = Keyword(table.GetAttribute("frame"), "void", "above", "below", "hsides", "lhs", "rhs", "vsides", "box", "border");
            if (HtmlLegacyAttributes.TryColor(table.GetAttribute("bordercolor"), out OfficeColor color)) Color = color;
        }

        internal bool HasWidth { get; }
        internal double Width { get; }
        internal string Rules { get; }
        internal string Frame { get; }
        internal OfficeColor? Color { get; }
        internal bool HasLines => Width > 0D || Rules.Length > 0 || Frame.Length > 0 || Color.HasValue;

        private static string Keyword(string? value, params string[] allowed) {
            string keyword = value?.Trim().ToLowerInvariant() ?? string.Empty;
            return allowed.Contains(keyword) ? keyword : string.Empty;
        }
    }
}
