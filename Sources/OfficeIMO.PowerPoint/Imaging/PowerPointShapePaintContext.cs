using OfficeIMO.Drawing;
using OfficeIMO.PowerPoint.OpenXml;

namespace OfficeIMO.PowerPoint;

/// <summary>What drawing a shape needs to know about its surroundings: where it is, how its groups stretch it and how to read pictures.</summary>
internal sealed class PowerPointShapePaintContext {
    internal PowerPointShapePaintContext(List<OfficeDiagnostic> diagnostics, Func<PowerPointPartRef, byte[]?> readImage,
        Func<byte[], OfficePictureColorEffects, CancellationToken, byte[]?>? recolor = null) {
        Diagnostics = diagnostics;
        ReadImage = readImage;
        Recolor = recolor ?? ((bytes, effects, token) => effects.Apply(bytes, token));
    }

    internal List<OfficeDiagnostic> Diagnostics { get; }

    /// <summary>Reads a picture within the limits of the export, or returns null when the output cannot show it.</summary>
    internal Func<PowerPointPartRef, byte[]?> ReadImage { get; }

    /// <summary>Changes the colors of a picture. An export does the same change to the same picture once.</summary>
    internal Func<byte[], OfficePictureColorEffects, CancellationToken, byte[]?> Recolor { get; }

    /// <summary>The upper left corner of the shape on the slide, which patterns are aligned to.</summary>
    internal double X { get; set; }
    internal double Y { get; set; }

    /// <summary>How much the groups of the shape stretch it.</summary>
    internal double ScaleX { get; set; } = 1D;
    internal double ScaleY { get; set; } = 1D;

    /// <summary>Whether a group turns or mirrors the shape.</summary>
    internal bool HasTransformedAncestor { get; set; }

    /// <summary>What to draw of text: everything, only the shadows and glows of its letters, or only its letters with an outline.</summary>
    internal PowerPointDrawnPart DrawnLetters { get; set; }

    /// <summary>The decoder of the caller for pictures that are drawn before the export itself.</summary>
    internal IOfficeRasterImageCodec? ImageCodec { get; set; }

    internal CancellationToken CancellationToken { get; set; }
}
