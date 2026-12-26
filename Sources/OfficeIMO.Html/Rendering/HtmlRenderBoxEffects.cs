using OfficeIMO.Drawing;

namespace OfficeIMO.Html;

/// <summary>Resolved paint effects of one box that go beyond opacity, clipping and 2D transforms.</summary>
internal sealed record HtmlRenderBoxEffects {
    internal OfficeBlendMode BlendMode { get; init; } = OfficeBlendMode.Normal;
    internal bool Isolate { get; init; }
    internal IReadOnlyList<OfficeBlendMode> BackgroundBlendModes { get; init; } = Array.Empty<OfficeBlendMode>();
    internal IReadOnlyList<HtmlRenderMaskLayer> MaskLayers { get; init; } = Array.Empty<HtmlRenderMaskLayer>();
    internal IReadOnlyList<HtmlCssFilter> Filters { get; init; } = Array.Empty<HtmlCssFilter>();
    /// <summary>Distance of the viewer from the children of this box in CSS pixels; null without perspective.</summary>
    internal double? Perspective { get; init; }
    internal string PerspectiveOrigin { get; init; } = "50% 50%";
    internal bool Preserve3D { get; init; }
    internal bool BackfaceHidden { get; init; }

    /// <summary>Whether the box paints as one group. Perspective only affects its children.</summary>
    internal bool GroupsPaint => BlendMode != OfficeBlendMode.Normal || Isolate || MaskLayers.Count > 0 || Filters.Count > 0;
}

/// <summary>Resolved glyph paint. Lengths are CSS pixels, so descendants inherit them unchanged.</summary>
internal sealed record HtmlRenderTextPaint {
    /// <summary>Glyph fill; null uses the text colour.</summary>
    internal OfficeColor? Fill { get; init; }
    internal double StrokeWidth { get; init; }
    /// <summary>Glyph outline; null uses the text colour.</summary>
    internal OfficeColor? StrokeColor { get; init; }
    /// <summary>The fill covers the inner half of the outline, as <c>paint-order: stroke</c> asks.</summary>
    internal bool StrokeFirst { get; init; }
    internal HtmlTextEmphasisMark? Emphasis { get; init; }
    internal OfficeColor? EmphasisColor { get; init; }
    internal bool EmphasisUnder { get; init; }
    internal bool EmphasisLeft { get; init; }

    internal bool HasStroke => StrokeWidth > 0D;
}

/// <summary>Stroke of a positioned text visual, centred on the glyph outlines.</summary>
internal sealed record HtmlRenderTextOutline(OfficeColor Color, double Width, bool BeforeFill);
