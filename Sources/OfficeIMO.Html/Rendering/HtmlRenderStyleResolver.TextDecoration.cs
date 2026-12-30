using AngleSharp.Dom;
using OfficeIMO.Drawing;

namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderStyleResolver {
    private readonly HashSet<IElement> _reportedDecorationGeometry = new();

    private void ResolveTextDecorationGeometry(IElement element, HtmlComputedStyle computed,
        HtmlRenderBoxStyle style, HtmlRenderBoxStyle? parent, bool ownsUnderline) {
        bool originatesDecoration = style.Display != "contents";
        bool overline = originatesDecoration && HtmlRenderCssValues.SplitWhitespace(computed.GetValue("text-decoration-line"))
            .Contains("overline", StringComparer.OrdinalIgnoreCase);
        if (overline) style.OverlineStyle = ResolveTextDecorationStyle(computed.GetValue("text-decoration-style"));
        bool ownsLine = overline || ownsUnderline || style.StrikethroughStyle != OfficeTextDecorationStyle.None
            && (parent == null || parent.UnderlineStyle == OfficeTextDecorationStyle.None);
        HtmlTextDecorationGeometry? ancestor = parent != null && CanReceiveTextDecoration(style.Display, style.Position, style.FloatSide)
            ? parent.DecorationGeometry : null;
        OfficeColor lineThroughColor = style.DecorationColor;
        if (ancestor != null) {
            if (style.OverlineStyle == OfficeTextDecorationStyle.None) style.OverlineStyle = parent!.OverlineStyle;
            if (style.StrikethroughStyle == OfficeTextDecorationStyle.None) {
                style.StrikethroughStyle = parent!.StrikethroughStyle;
                lineThroughColor = ancestor.LineThroughColor;
            }
        }
        bool decorated = style.UnderlineStyle != OfficeTextDecorationStyle.None
            || style.StrikethroughStyle != OfficeTextDecorationStyle.None || style.OverlineStyle != OfficeTextDecorationStyle.None;
        if (!decorated) return;
        string thickness = computed.GetValue("text-decoration-thickness").Trim().ToLowerInvariant();
        // As in browsers, every element decides this for its own text, also under a line of an ancestor.
        style.DecorationInkSkipping = computed.GetValue("text-decoration-skip-ink").Trim().ToLowerInvariant() switch {
            "none" => HtmlDecorationInkSkipping.None,
            "all" => HtmlDecorationInkSkipping.All,
            _ => HtmlDecorationInkSkipping.Auto
        };
        // A line belongs to the box that declares it, so descendants without one of their own continue it.
        bool propagated = ancestor != null && (ancestor.IsExplicit || !ownsLine);
        if (propagated) {
            style.DecorationGeometry = ancestor;
            style.DecorationColor = parent!.DecorationColor;
        } else {
            string offset = computed.GetValue("text-underline-offset").Trim().ToLowerInvariant();
            double? authoredThickness = thickness.Length > 0 && thickness != "auto" && thickness != "from-font"
                && TryResolveLength(thickness, style.Font.Size, style.Font.Size, _rootFontSize, out double parsed) ? parsed : null;
            double? authoredOffset = offset.Length > 0 && offset != "auto"
                && TryResolveLength(offset, style.Font.Size, style.Font.Size, _rootFontSize, out double parsedOffset) ? parsedOffset : null;
            style.DecorationGeometry = HtmlTextDecorationGeometry.Create(style.Font.Size, style.BaselineOffset, lineThroughColor,
                authoredThickness, authoredOffset, overline);
        }
        bool isExplicit = style.DecorationGeometry!.IsExplicit;
        string position = computed.GetValue("text-underline-position").Trim().ToLowerInvariant();
        var boundaries = new List<string>();
        if (originatesDecoration && thickness == "from-font") boundaries.Add("from-font thickness has no qualified selected-face decoration metrics");
        if (style.WritingMode != "horizontal-tb" || element.LocalName is "input" or "textarea" or "select") {
            if (isExplicit) boundaries.Add("vertical and form-control decoration geometry uses existing automatic paint");
            style.DecorationGeometry = null;
            style.OverlineStyle = OfficeTextDecorationStyle.None;
            isExplicit = false;
        } else if (!isExplicit && style.TextShadows.Count > 0) {
            // The text itself carries an automatic line into its shadow.
            style.DecorationGeometry = null;
        }
        if (isExplicit && style.UnderlineStyle != OfficeTextDecorationStyle.None && position.Length > 0 && position != "auto")
            boundaries.Add("special underline positioning uses the alphabetic baseline");
        if (isExplicit && style.TextShadows.Count > 0)
            boundaries.Add("decoration shadow paint is not projected with explicit vector geometry");
        if (isExplicit && propagated && Math.Abs(style.Font.Size - parent!.Font.Size) > 0.000001D
            && (style.OverlineStyle != OfficeTextDecorationStyle.None || style.StrikethroughStyle != OfficeTextDecorationStyle.None))
            boundaries.Add("mixed-size descendants use their own em box for propagated overline and line-through placement");
        if (isExplicit && propagated && originatesDecoration
            && HasAuthoredValue(computed, "text-decoration-line")
            && HtmlRenderCssValues.SplitWhitespace(computed.GetValue("text-decoration-line"))
                .Any(line => string.Equals(line, "underline", StringComparison.OrdinalIgnoreCase)
                    || string.Equals(line, "overline", StringComparison.OrdinalIgnoreCase)
                    || string.Equals(line, "line-through", StringComparison.OrdinalIgnoreCase)))
            boundaries.Add("nested independently authored decorations share one resolved decoration band");
        if (isExplicit && propagated && style.Display == "inline"
            && (style.MarginLeft != 0D || style.MarginRight != 0D || style.HorizontalInsets != 0D))
            boundaries.Add("propagated decoration continuity across descendant inline margins, borders and padding is not qualified");
        if (isExplicit && (IsPatterned(style.UnderlineStyle)
            || IsPatterned(style.OverlineStyle) || IsPatterned(style.StrikethroughStyle)))
            boundaries.Add("non-solid pattern phase, spacing and ink use bounded vector approximations");
        if (boundaries.Count > 0 && _reportedDecorationGeometry.Add(element)) {
            string boundary = string.Join("; ", boundaries);
            _diagnostics.Add("OfficeIMO.Html.Renderer", HtmlRenderDiagnosticCodes.TextDecorationThicknessApproximated,
                "Text decoration geometry is partially represented: " + boundary + ".",
                OfficeDiagnosticSeverity.Warning, DescribeSource(element), boundary, OfficeConversionLossKind.Approximation);
        }
        if (overline && style.DecorationGeometry == null)
            _diagnostics.Add("OfficeIMO.Html.Renderer", HtmlRenderDiagnosticCodes.TextDecorationLineUnsupported,
                "Overline is omitted in this specialized text context.", OfficeDiagnosticSeverity.Warning,
                DescribeSource(element), "text-decoration-line=overline", OfficeConversionLossKind.Omission);
    }

    private static bool IsPatterned(OfficeTextDecorationStyle style) =>
        style != OfficeTextDecorationStyle.None && style != OfficeTextDecorationStyle.Single;

    private bool CanReceiveTextDecoration(string display, string position, string floatSide) =>
        display is "inline" or "contents"
        && position.Trim().ToLowerInvariant() is not ("absolute" or "fixed")
        && (string.IsNullOrWhiteSpace(floatSide) || string.Equals(floatSide.Trim(), "none", StringComparison.OrdinalIgnoreCase)
            // Continuous output keeps footnotes in flow rather than extracting them.
            || _options.Mode != HtmlRenderMode.Paged && string.Equals(floatSide.Trim(), "footnote", StringComparison.OrdinalIgnoreCase));
}
