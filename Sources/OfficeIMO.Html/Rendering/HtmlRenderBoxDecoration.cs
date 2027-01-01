namespace OfficeIMO.Html;

/// <summary>
/// The border, background and shadows of one box, or its outline, which a page or column paints again for the part that it shows.
/// The layout box that carries it has the border box geometry; the visuals that it replaces refer to the same instance.
/// </summary>
internal sealed class HtmlRenderBoxDecoration {
    internal HtmlRenderBoxDecoration(Func<double, double, double, double, IReadOnlyList<HtmlRenderVisual>> paint,
        bool clone, double insetTop, double insetBottom, HashSet<string>? reported = null) {
        Paint = paint;
        Clone = clone;
        InsetTop = insetTop;
        InsetBottom = insetBottom;
        Reported = reported ?? new HashSet<string>(StringComparer.Ordinal);
    }

    /// <summary>Paints the decoration for a border box at a position and size. Null once the pages are complete.</summary>
    internal Func<double, double, double, double, IReadOnlyList<HtmlRenderVisual>>? Paint { get; private set; }

    /// <summary>Whether each part has a decoration of its own instead of a slice of the unbroken one.</summary>
    internal bool Clone { get; }

    /// <summary>Whether the box has started before this part.</summary>
    internal bool Continues { get; private init; }

    /// <summary>Border and padding that each part of a cloned box repeats above its content.</summary>
    internal double InsetTop { get; }

    /// <summary>Border and padding that each part of a cloned box repeats below its content.</summary>
    internal double InsetBottom { get; }

    /// <summary>What painting the box and its parts has reported, so that further parts do not repeat it.</summary>
    internal HashSet<string> Reported { get; }

    /// <summary>The decoration of one part, which another page can divide again.</summary>
    internal HtmlRenderBoxDecoration ForPart(bool continues) => new(Paint!, Clone, InsetTop, InsetBottom, Reported) { Continues = continues };

    // The delegate refers to the layout engine, which finished pages must not keep alive.
    internal void Release() => Paint = null;
}

/// <summary>
/// The clip path of a box that spanning boxes divide. Its geometry is known only once all parts have their height, so until then
/// the group clips to the whole part. The offsets lead from the group to the border box of the part.
/// </summary>
internal sealed record HtmlRenderDividedClipPath(
    object Part, Func<double, HtmlCssResolvedClipPath?> Resolve, double OffsetX, double OffsetY);

/// <summary>A clip path that each part of a box resolves against its own size.</summary>
internal sealed record HtmlRenderClonedClipPath(
    Func<double, HtmlCssResolvedClipPath?> Resolve, double X, double Y, double Width, double Height) {
    internal HtmlRenderClonedClipPath Translate(double x, double y) => this with { X = X + x, Y = Y + y };
}
