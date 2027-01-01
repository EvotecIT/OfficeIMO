using AngleSharp.Dom;
using OfficeIMO.Drawing;

namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderStyleResolver {
    private static readonly OfficeColor MarkHighlightColor = OfficeColor.FromRgb(255, 255, 0);
    private static readonly OfficeColor FieldsetBorderColor = OfficeColor.FromRgb(192, 192, 192);

    private readonly Dictionary<IElement, (INode? First, INode? Last)> _substantialChildEdges = new();
    private bool? _quirksMode;

    private bool IsQuirksMode(IElement element) => _quirksMode ??= HtmlComputedStyleEngine.UsesQuirksRendering(element.Owner);

    /// <summary>
    /// Removes the default margins that the HTML Standard's quirks rendering rules drop at the edges of the body
    /// and of table cells, and restores the form's bottom margin. Authored margins are applied afterwards and win.
    /// </summary>
    private void ApplyQuirksMargins(IElement element, string tag, double fontSize, HtmlRenderBoxStyle style) {
        if (tag == "form") {
            if (IsQuirksMode(element)) style.MarginBottom = fontSize;
            return;
        }
        if (tag is not ("p" or "h1" or "h2" or "h3" or "h4" or "h5" or "h6" or "ul" or "ol" or "dl" or "blockquote"
            or "pre" or "dir" or "menu" or "listing" or "plaintext" or "xmp")) return;
        IElement? parent = element.ParentElement;
        if (parent == null) return;
        bool cell = IsTableCellElement(parent);
        if (!cell && !parent.LocalName.Equals("body", StringComparison.OrdinalIgnoreCase) || !IsQuirksMode(element)) return;
        (INode? firstChild, INode? lastChild) = GetSubstantialChildEdges(parent);
        bool first = ReferenceEquals(firstChild, element);
        bool last = cell && ReferenceEquals(lastChild, element);
        if (!first && !last) return;
        bool blank = !element.HasChildNodes || !element.ChildNodes.Any(IsSubstantial);
        if (first || last && blank) style.MarginTop = 0D;
        if (last && tag == "p" || first && blank) style.MarginBottom = 0D;
    }

    /// <summary>
    /// Buttons and drop-down lists include padding and border in an authored size. Text fields do so only in quirks mode.
    /// </summary>
    private bool UsesBorderBoxByDefault(IElement element, string tag) {
        if (tag is "button" or "select") return true;
        if (tag == "textarea") return IsQuirksMode(element);
        if (tag != "input") return false;
        return element.GetAttribute("type")?.Trim().ToLowerInvariant() switch {
            "button" or "submit" or "reset" or "checkbox" or "radio" or "color" or "search" => true,
            "image" => false,
            _ => IsQuirksMode(element)
        };
    }

    /// <summary>Returns the side that the align attribute floats an image or table to, or null.</summary>
    internal static string? ResolveLegacyFloatSide(IElement element) {
        if (element.LocalName is not ("img" or "table" or "iframe")) return null;
        string? align = element.GetAttribute("align")?.Trim().ToLowerInvariant();
        return align is "left" or "right" ? align : null;
    }

    /// <summary>Applies the align attribute of images and tables and the clear attribute of line breaks where CSS says nothing.</summary>
    private static void ApplyLegacyFloat(IElement element, string tag, HtmlComputedStyle computed, HtmlRenderBoxStyle style) {
        if (ResolveLegacyFloatSide(element) is string side && !HasAuthoredValue(computed, "float")) style.FloatSide = side;
        if (tag != "br" || HasAuthoredValue(computed, "clear")) return;
        style.ClearSide = element.GetAttribute("clear")?.Trim().ToLowerInvariant() switch {
            "left" => "left",
            "right" => "right",
            "all" or "both" => "both",
            _ => style.ClearSide
        };
    }

    /// <summary>Reads hspace and vspace for the sides without an authored margin.</summary>
    private static void ApplyLegacyImageSpacing(IElement element, HtmlComputedStyle computed, HtmlRenderBoxStyle style) {
        if (HtmlLegacyAttributes.TryPixels(element.GetAttribute("hspace"), out double horizontal)) {
            if (!HasAuthoredValue(computed, "margin-left")) style.MarginLeft = horizontal;
            if (!HasAuthoredValue(computed, "margin-right")) style.MarginRight = horizontal;
        }
        if (HtmlLegacyAttributes.TryPixels(element.GetAttribute("vspace"), out double vertical)) {
            if (!HasAuthoredValue(computed, "margin-top")) style.MarginTop = vertical;
            if (!HasAuthoredValue(computed, "margin-bottom")) style.MarginBottom = vertical;
        }
    }

    private static bool IsNestedList(IElement element) {
        for (IElement? ancestor = element.ParentElement; ancestor != null; ancestor = ancestor.ParentElement) {
            if (ancestor.LocalName is "ul" or "ol") return true;
        }
        return false;
    }

    private static bool IsInsideList(IElement element) {
        for (IElement? ancestor = element.ParentElement; ancestor != null; ancestor = ancestor.ParentElement) {
            if (ancestor.LocalName is "ul" or "ol" or "menu" or "dir" or "dl") return true;
        }
        return false;
    }

    // Sibling navigation searches the parent's child list on every step, so each parent is walked once.
    private (INode? First, INode? Last) GetSubstantialChildEdges(IElement parent) {
        if (_substantialChildEdges.TryGetValue(parent, out (INode? First, INode? Last) edges)) return edges;
        foreach (INode child in parent.ChildNodes) {
            if (!IsSubstantial(child)) continue;
            edges.First ??= child;
            edges.Last = child;
        }
        _substantialChildEdges[parent] = edges;
        return edges;
    }

    // A non-breaking space is content, unlike the spaces that CSS collapses.
    private static bool IsSubstantial(INode node) =>
        node.NodeType == NodeType.Element || node.NodeType == NodeType.Text && node.TextContent.Trim(' ', '\t', '\r', '\n', '\f').Length > 0;

    /// <summary>Applies the bgcolor attribute and the highlight of a mark element where no authored background exists.</summary>
    private static void ApplyDefaultBackground(IElement element, string tag, HtmlComputedStyle computed, HtmlRenderBoxStyle style) {
        bool legacy = tag is "body" or "table" or "thead" or "tbody" or "tfoot" or "tr" or "td" or "th";
        if (!legacy && tag != "mark" || HasAuthoredValue(computed, "background-color") || HasAuthoredValue(computed, "background")) return;
        if (tag == "mark") style.BackgroundColor = MarkHighlightColor;
        else if (HtmlLegacyAttributes.TryColor(element.GetAttribute("bgcolor"), out OfficeColor color)) style.BackgroundColor = color;
    }

    /// <summary>Frames a fieldset that author CSS leaves alone, as every browser does.</summary>
    private static void ApplyFieldsetDefaults(HtmlComputedStyle computed, double fontSize, HtmlRenderBoxStyle style) {
        style.Borders = new HtmlRenderBorderEdges(
            ResolveDefaultBorderSide(computed, "border-top", style.Borders.Top, 2D, FieldsetBorderColor, "groove"),
            ResolveDefaultBorderSide(computed, "border-right", style.Borders.Right, 2D, FieldsetBorderColor, "groove"),
            ResolveDefaultBorderSide(computed, "border-bottom", style.Borders.Bottom, 2D, FieldsetBorderColor, "groove"),
            ResolveDefaultBorderSide(computed, "border-left", style.Borders.Left, 2D, FieldsetBorderColor, "groove"));
        style.BorderDeclared = true;
        if (!HasAuthoredValue(computed, "padding-top")) style.PaddingTop = fontSize * 0.35D;
        if (!HasAuthoredValue(computed, "padding-right")) style.PaddingRight = fontSize * 0.75D;
        if (!HasAuthoredValue(computed, "padding-bottom")) style.PaddingBottom = fontSize * 0.625D;
        if (!HasAuthoredValue(computed, "padding-left")) style.PaddingLeft = fontSize * 0.75D;
        if (!HasAuthoredValue(computed, "margin-left")) style.MarginLeft = 2D;
        if (!HasAuthoredValue(computed, "margin-right")) style.MarginRight = 2D;
    }

    private static void ApplyLegendDefaults(HtmlComputedStyle computed, HtmlRenderBoxStyle style) {
        if (!HasAuthoredValue(computed, "padding-left")) style.PaddingLeft = 2D;
        if (!HasAuthoredValue(computed, "padding-right")) style.PaddingRight = 2D;
    }

    /// <summary>
    /// Draws one side of a border that the browser adds by itself. An authored shorthand replaces the side;
    /// an authored width, line style or color changes only that part of the default line.
    /// </summary>
    private static HtmlRenderBorderSide ResolveDefaultBorderSide(HtmlComputedStyle computed, string side,
        HtmlRenderBorderSide authored, double defaultWidth, OfficeColor defaultColor, string defaultLine = "solid") {
        if (HasAuthoredValue(computed, "border") || HasAuthoredValue(computed, side)) return authored;
        string line = IsAuthored("-style") ? authored.Style : defaultLine;
        bool resetsWidth = computed.IsResetValue(side + "-width")
            || computed.IsResetValue("border-width") && !computed.IsSpecifiedValue(side + "-width");
        double width = resetsWidth ? 3D : IsAuthored("-width") ? authored.Width : defaultWidth;
        OfficeColor color = IsAuthored("-color") ? authored.Color : defaultColor;
        // A hidden side still removes the lines next to it in a collapsed table.
        return width > 0D && line is not ("none" or "hidden") ? new HtmlRenderBorderSide(width, line, color)
            : new HtmlRenderBorderSide(0D, line == "hidden" ? "hidden" : "none", color);

        bool IsAuthored(string component) =>
            HasAuthoredValue(computed, side + component) || HasAuthoredValue(computed, "border" + component);
    }

    /// <summary>Reads the cellpadding of the table that owns a cell, which replaces the default cell padding.</summary>
    private static double ResolveDefaultCellPadding(IElement cell) {
        for (IElement? ancestor = cell.ParentElement; ancestor != null; ancestor = ancestor.ParentElement) {
            if (!ancestor.LocalName.Equals("table", StringComparison.OrdinalIgnoreCase)) continue;
            return HtmlLegacyAttributes.TryPixels(ancestor.GetAttribute("cellpadding"), out double padding) ? padding : 1D;
        }
        return 1D;
    }

    // A row or row group with authored vertical-align keeps it, so its valign attribute no longer applies.
    private string? ResolveInheritedLegacyVerticalAlignment(IElement cell) {
        for (IElement? part = cell.ParentElement; part != null && part.LocalName is "tr" or "thead" or "tbody" or "tfoot"; part = part.ParentElement) {
            if (IsPropertyAuthored(part, "vertical-align")) return null;
            if (ResolveLegacyVerticalAlignment(part) is string alignment) return alignment;
        }
        return null;
    }

    /// <summary>Maps the valign attribute of a table part to vertical-align, or returns null.</summary>
    private static string? ResolveLegacyVerticalAlignment(IElement element) =>
        element.GetAttribute("valign")?.Trim().ToLowerInvariant() switch {
            "top" => "top",
            "middle" or "center" => "middle",
            "bottom" => "bottom",
            "baseline" => "baseline",
            _ => null
        };
}
