using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

internal sealed class PdfPageTilingPatternResource {
    public PdfPageTilingPatternResource(
        OfficeDrawing tile,
        double horizontalStep,
        double verticalStep,
        Matrix2D matrix,
        double boundingBoxX,
        double boundingBoxTop,
        bool uncolored,
        bool consumesInheritedLineState,
        bool hasMalformedStrictInvocation,
        PdfStream sourceStream, PdfDictionary sourceResources) {
        Tile = tile;
        HorizontalStep = horizontalStep;
        VerticalStep = verticalStep;
        Matrix = matrix;
        BoundingBoxX = boundingBoxX;
        BoundingBoxTop = boundingBoxTop;
        Uncolored = uncolored;
        ConsumesInheritedLineState = consumesInheritedLineState;
        HasMalformedStrictInvocation = hasMalformedStrictInvocation;
        SourceStream = sourceStream;
        SourceResources = sourceResources;
    }

    public OfficeDrawing Tile { get; }
    /// <summary>Patterns the tile paints, including those inside their own tiles.</summary>
    public long NestedPatternCount => _nestedPatternCount ??= OfficeDrawingTilingPattern.CountExpandedPatterns(Tile);
    private long? _nestedPatternCount;
    public double HorizontalStep { get; }
    public double VerticalStep { get; }
    public Matrix2D Matrix { get; }
    public double BoundingBoxX { get; }
    public double BoundingBoxTop { get; }
    public bool Uncolored { get; }
    public bool ConsumesInheritedLineState { get; }
    public bool HasMalformedStrictInvocation { get; }
    /// <summary>The scale of the content the tile's shadings were sampled for, or null when it has none.</summary>
    public double? ShadingScale { get; init; }
    /// <summary>Original pattern graph retained for operation-specific preservation fingerprints.</summary>
    internal PdfStream SourceStream { get; }
    internal PdfDictionary SourceResources { get; }
}

internal sealed class PdfPageTilingPatternPaint {
    public PdfPageTilingPatternPaint(PdfPageTilingPatternResource resource, OfficeTransform transform, OfficeColor? tint, double opacity) {
        Resource = resource;
        Transform = transform;
        Tint = tint;
        Opacity = opacity;
    }

    public PdfPageTilingPatternResource Resource { get; }
    public OfficeTransform Transform { get; }
    public OfficeColor? Tint { get; }
    public double Opacity { get; }
}
