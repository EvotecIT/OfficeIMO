namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderStyleResolver {
    private static string ResolveTextVerticalAlign(string tag, HtmlComputedStyle computed) {
        // HTML's script alignment is a user-agent default. An authored baseline or
        // initial/unset reset overrides it independently of the element's font size.
        if (!computed.IsOriginRevertedValue("vertical-align")) {
            if (computed.IsResetValue("vertical-align")) return "baseline";
            string value = computed.GetValue("vertical-align").Trim().ToLowerInvariant();
            if (value.Length > 0) return value;
        }
        return tag == "sup" ? "super" : tag == "sub" ? "sub" : "baseline";
    }

    private static int ResolveTextBaselineLevel(string verticalAlign, int inherited) => verticalAlign switch {
        "super" => inherited + 1,
        "sub" => inherited - 1,
        "baseline" or "middle" or "text-top" or "text-bottom" or "top" or "bottom" => inherited,
        _ => 0
    };

    // CSS 2.1 10.8.1 for an inline text box: its box is the line box around the font's own box, and
    // the keywords place it against the parent's font box. The parent's x-height is 0.5em.
    private double ResolveVerticalAlignKeywordShift(string verticalAlign, HtmlRenderBoxStyle text, HtmlRenderBoxStyle? parent) {
        InlineFontBox box = MeasureFontBox(text);
        InlineFontBox parentBox = MeasureFontBox(parent ?? text);
        return verticalAlign switch {
            "middle" => (box.LineAscent - box.LineDescent) / 2D - (parent ?? text).Font.Size * 0.25D,
            "text-top" => box.LineAscent - parentBox.Ascent,
            "text-bottom" => parentBox.Descent - box.LineDescent,
            _ => 0D
        };
    }

    private InlineFontBox MeasureFontBox(HtmlRenderBoxStyle style) {
        if (_measureFontBox?.Invoke(style) is { } measured) return measured;
        double ascent = style.Font.Size * 0.8D, descent = style.Font.Size * 0.2D;
        double leading = (style.LineHeight - ascent - descent) / 2D;
        return new InlineFontBox(ascent, descent, ascent + leading, descent + leading);
    }

    private double ResolveTextBaselineOffset(
        string verticalAlign,
        double inheritedOffset,
        double parentFontSize,
        double fontSize,
        double lineHeight) {
        // Font size is already resolved, including the sup/sub default. CSS
        // vertical-align changes displacement, never the measurement or paint font.
        // CSS leaves the script positions open. Browsers raise by a third and lower by a fifth of the
        // parent's size, plus a pixel, which also decides how much such a line grows.
        if (verticalAlign == "super") return inheritedOffset - (parentFontSize / 3D + 1D);
        if (verticalAlign == "sub") return inheritedOffset + parentFontSize / 5D + 1D;
        if (verticalAlign == "baseline") return inheritedOffset;
        return TryResolveLength(verticalAlign, lineHeight, fontSize, _rootFontSize, out double shift)
            ? inheritedOffset - shift
            : inheritedOffset;
    }
}

/// <summary>The box of a font and the line box around it, as distances from the baseline.</summary>
internal readonly record struct InlineFontBox(double Ascent, double Descent, double LineAscent, double LineDescent);
