using OfficeIMO.Drawing;

namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderLayoutEngine {
    /// <summary>Lays out vertical margin text with lines of the given length and returns the width of all lines and the length of the longest one.</summary>
    private (HtmlInlineLayout Layout, double Extent, double Length) LayoutPageMarginVerticalText(string text, HtmlCssPageMarginTemplate box, double lineLength) {
        if (text.Length == 0 || box.Font.Size <= 0D) return (new HtmlInlineLayout(Array.Empty<HtmlRenderVisual>(), 0D), 0D, 0D);
        HtmlInlineLayout inline = LayoutPageMarginShapedText(text, box, lineLength);
        double length = 0D;
        foreach (HtmlRenderText line in inline.Visuals.OfType<HtmlRenderText>()) length = Math.Max(length, Math.Abs(line.TextAdvanceWidth ?? line.Width));
        return (TransformSidewaysVerticalInlineLayout(inline, box.Typography,
            "@page @" + GetMarginBoxName(box.Position), null, lineLength), inline.Height, length);
    }

    /// <summary>
    /// Paints vertical margin text. Text alignment moves it along the height, and vertical alignment places
    /// the lines across the width, starting at the side where the first line stands.
    /// </summary>
    private void AppendVerticalPageMarginText(ICollection<HtmlRenderVisual> target, HtmlRenderPage page, HtmlCssPageMarginTemplate box,
        IReadOnlyDictionary<HtmlCssPageMarginPosition, PageMarginAxisBounds> bounds, string text, string source) {
        if (!TryGetPageMarginContentBounds(page, box, bounds, 0D, out double x, out double y, out double width, out double height)) return;
        (HtmlInlineLayout layout, double extent, double length) = LayoutPageMarginVerticalText(text, box, height);
        double offset = ResolvePageMarginVerticalOffset(box, width, extent);
        double textX = StartsVerticalBlocksAtRight(box.Typography.WritingMode) ? x + width - offset - extent : x + offset;
        _fontUsage?.Observe(text, box.Font.FamilyName, box.Typography.FontDescriptor);
        IReadOnlyList<HtmlRenderVisual> visuals = layout.Visuals.Select(visual => visual.Translate(textX, y, _paintOrder++)).ToArray();
        bool clipWidth = extent > width + 0.0001D, clipHeight = height <= 0D || length > height + 0.01D;
        if (clipWidth || clipHeight) {
            visuals = new HtmlRenderVisual[] {
                new HtmlRenderClipGroup(x, y, width, height, clipWidth, clipHeight, visuals, _paintOrder++, source)
            };
            if (_reportedMarginTextOverflow.Add(source)) {
                _diagnostics.Add(ComponentName, HtmlRenderDiagnosticCodes.GeneratedContentUnsupported,
                    clipHeight ? "Generated page-margin text exceeded the height of its margin box and was clipped."
                        : "Generated page-margin text exceeded the width of its margin box and was clipped.",
                    OfficeDiagnosticSeverity.Warning, source, clipHeight ? "margin-height" : "margin-width", OfficeConversionLossKind.Omission);
            }
        }
        AppendPageMarginVisuals(target, page, box, bounds, visuals, x, y, width, height, 0D, source);
    }
}
