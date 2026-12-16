namespace OfficeIMO.Drawing;

/// <summary>Resolves logical and distributed alignment to the physical alignment the shared text layout draws.</summary>
internal static class OfficeAlignmentResolver {
    /// <summary>
    /// Returns <see cref="OfficeAlignment.Left"/>, <see cref="OfficeAlignment.Center"/>, <see cref="OfficeAlignment.Right"/>
    /// or <see cref="OfficeAlignment.Justify"/>. Start and End follow the text direction; Distribute justifies.
    /// </summary>
    internal static OfficeAlignment ToPhysical(OfficeAlignment alignment, bool rightToLeft = false) => alignment switch {
        OfficeAlignment.Start => rightToLeft ? OfficeAlignment.Right : OfficeAlignment.Left,
        OfficeAlignment.End => rightToLeft ? OfficeAlignment.Left : OfficeAlignment.Right,
        OfficeAlignment.Distribute => OfficeAlignment.Justify,
        _ => alignment
    };

    /// <summary>Whether lines are stretched to the full width.</summary>
    internal static bool Justifies(OfficeAlignment alignment) => alignment is OfficeAlignment.Justify or OfficeAlignment.Distribute;

    /// <summary>Whether the last line of a paragraph is stretched too.</summary>
    internal static bool JustifiesLastLine(OfficeAlignment alignment) => alignment == OfficeAlignment.Distribute;
}
