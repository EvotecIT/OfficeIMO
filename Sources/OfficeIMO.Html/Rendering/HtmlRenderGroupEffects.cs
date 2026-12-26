using OfficeIMO.Drawing;

namespace OfficeIMO.Html;

/// <summary>
/// Paint effects of one group besides its 2D transform and opacity. The group filters its content, then masks it, applies
/// its opacity, blends it and transforms the result.
/// </summary>
internal sealed record HtmlRenderGroupEffects {
    internal OfficeBlendMode BlendMode { get; init; } = OfficeBlendMode.Normal;
    /// <summary>Whether blend modes inside the group must not reach the paint behind it.</summary>
    internal bool Isolated { get; init; }
    /// <summary>Paint whose luminosity is the opacity of the group; null without a mask. It shows nothing outside its paint.</summary>
    internal IReadOnlyList<HtmlRenderVisual>? Mask { get; init; }
    internal IReadOnlyList<HtmlCssFilter> Filters { get; init; } = Array.Empty<HtmlCssFilter>();
    internal HtmlRenderGroup3D? ThreeD { get; init; }

    internal bool CompositesAsGroup => BlendMode != OfficeBlendMode.Normal || Isolated || Mask != null;

    internal HtmlRenderGroupEffects Translate(double x, double y) => x == 0D && y == 0D || Mask == null && ThreeD == null ? this : this with {
        Mask = Mask?.Select((visual, index) => visual.Translate(x, y, index)).ToArray(),
        ThreeD = ThreeD?.Translate(x, y)
    };
}

/// <summary>The part of a group in a 3D scene. <see cref="Element"/> and <see cref="Parent"/> tell which group projects it.</summary>
internal sealed record HtmlRenderGroup3D(object? Element, object? Parent) {
    /// <summary>The box's own 3D transform; null when it stays in the plane of its parent.</summary>
    internal HtmlMatrix3D? Transform { get; init; }
    /// <summary>Projection of the children.</summary>
    internal HtmlMatrix3D? Perspective { get; init; }
    internal bool Preserve3D { get; init; }
    internal bool BackfaceHidden { get; init; }

    internal HtmlRenderGroup3D Translate(double x, double y) => this with {
        Transform = Transform?.Around(x, y, 0D),
        Perspective = Perspective?.Around(x, y, 0D)
    };
}
