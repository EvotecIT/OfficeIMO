using AngleSharp.Dom;
using OfficeIMO.Drawing;

namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderLayoutEngine {
    private readonly HtmlDisclosureState _disclosures = new HtmlDisclosureState();

    /// <summary>
    /// Closed disclosures expose their first summary element only. This filters
    /// direct text as well as elements, before layout or intrinsic measurement;
    /// authored child display values cannot open the disclosure's content slot.
    /// </summary>
    private bool IsClosedDisclosureChild(INode node) => _disclosures.IsClosedChild(node);

    /// <summary>Applies the same ancestor disclosure state to independently collected bookmark text.</summary>
    private bool IsInsideClosedDisclosure(INode node) => _disclosures.IsInsideClosedContent(node);

    /// <summary>Draws the triangle that shows whether a details element is open. It is vector paint, so it needs no font.</summary>
    private HtmlListMarker? ResolveDisclosureMarker(IElement summary, HtmlRenderBoxStyle style) {
        IElement? details = summary.ParentElement;
        if (details == null || !string.Equals(details.LocalName, "details", StringComparison.OrdinalIgnoreCase)
            || !ReferenceEquals(summary, details.Children.FirstOrDefault(child => string.Equals(child.LocalName, "summary", StringComparison.OrdinalIgnoreCase)))
            || style.Display != "list-item" && style.DisplayWasSpecified
            || style.ListStyleType == "none" && (_styleResolver.IsPropertyAuthored(summary, "list-style") || _styleResolver.IsPropertyAuthored(summary, "list-style-type"))
            || _generatedContent.Suppresses(summary, HtmlPseudoElementKind.Marker)) return null;
        if (_generatedContent.TryGetContent(summary, HtmlPseudoElementKind.Marker, out HtmlGeneratedContent authored))
            return authored.Text.Length == 0 ? null : new HtmlListMarker(ApplyTextTransform(authored.Text, style), style, "inside");
        double size = style.Font.Size;
        if (size <= 0D) return null;
        double side = size * 0.66D, depth = size * 0.54D;
        bool open = details.HasAttribute("open");
        bool rightToLeft = string.Equals(style.Direction, "rtl", StringComparison.OrdinalIgnoreCase);
        OfficeShape triangle = open
            ? OfficeShape.Polygon(new OfficePoint(0D, 0D), new OfficePoint(side, 0D), new OfficePoint(side / 2D, depth))
            : rightToLeft
                ? OfficeShape.Polygon(new OfficePoint(depth, 0D), new OfficePoint(depth, side), new OfficePoint(0D, side / 2D))
                : OfficeShape.Polygon(new OfficePoint(0D, 0D), new OfficePoint(depth, side / 2D), new OfficePoint(0D, side));
        triangle.FillColor = style.Color;
        triangle.StrokeWidth = 0D;
        var visuals = new List<HtmlRenderVisual>();
        if (style.PaintVisible) visuals.Add(new HtmlRenderShape(triangle, rightToLeft ? size - (open ? side : depth) : 0D, 0D, 0, source: "list-marker"));
        var block = new HtmlRenderFlowBlock(size, size * 0.68D, visuals, HtmlPageBreakTarget.None, HtmlPageBreakTarget.None, true, "list-marker");
        return new HtmlListMarker(string.Empty, style, "inside", block);
    }

    /// <summary>A marker followed by block content, such as a heading, stands on a line of its own above it.</summary>
    private HtmlRenderFlowBlock? CreateDisclosureMarkerLine(IElement summary, HtmlRenderBoxStyle style, double contentWidth) {
        HtmlListMarker? marker = ResolveDisclosureMarker(summary, style);
        if (marker == null) return null;
        HtmlInlineLayout line = LayoutInlineRuns(new List<HtmlInlineRun> { CreateListMarkerRun(marker, summary) }, contentWidth, style, summary);
        return line.Height <= 0D ? null : new HtmlRenderFlowBlock(contentWidth, line.Height, line.Visuals,
            HtmlPageBreakTarget.None, HtmlPageBreakTarget.None, true, "list-marker");
    }
}
