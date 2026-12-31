using OfficeIMO.Drawing;

namespace OfficeIMO;

/// <summary>A stored chart fill other than one color or a linear gradient. One instance serves every point that shares the fill,
/// so its image is created once.</summary>
internal abstract class OfficeChartFill {
    /// <summary>The color that stands for the fill where only one can be shown, or null.</summary>
    internal abstract OfficeColor? Color { get; }

    /// <summary>The color below the edges of the fill, or null when something shows through it.</summary>
    internal abstract OfficeColor? Base { get; }

    private OfficeChartFill? _inverted;

    /// <summary>The fill of a negative bar that is inverted. All bars of a series share it, and so its image.</summary>
    internal OfficeChartFill Inverted => _inverted ??= Invert();

    private protected virtual OfficeChartFill Invert() => this;

    /// <summary>How strong the shadow of a fill without a <see cref="Base"/> is, from 0 to 1.</summary>
    internal virtual double ShadowOpacity => 0D;

    /// <summary>Whether the fill covers what is below it.</summary>
    private protected static OfficeColor? Opaque(OfficeColor color, bool opaque) => opaque ? color : null;
}

/// <summary>One of the preset patterns.</summary>
internal sealed class OfficeChartPatternFill : OfficeChartFill {
    /// <summary>The side of the repeated image, in pixels and in points: Office draws one pixel of a pattern as one point.</summary>
    internal const int TileSize = 64;

    private byte[]? _tile;

    internal OfficeChartPatternFill(OfficePresetPatternType pattern, OfficeColor foreground, OfficeColor background) {
        Pattern = pattern;
        // The image needs real colors, and a chart has no theme of its own.
        Foreground = foreground.Resolve(OfficeTheme.Default);
        Background = background.Resolve(OfficeTheme.Default);
    }

    internal OfficePresetPatternType Pattern { get; }
    internal OfficeColor Foreground { get; }
    internal OfficeColor Background { get; }

    internal override OfficeColor? Color => Background;
    internal override OfficeColor? Base => Opaque(Background, Foreground.A == 255 && Background.A == 255);
    private protected override OfficeChartFill Invert() => new OfficeChartPatternFill(Pattern, Background, Foreground);

    internal override double ShadowOpacity {
        get {
            double coverage = Enumerable.Range(0, 64).Average(pixel => OfficePresetPatterns.GetCoverage(Pattern, pixel & 7, pixel >> 3));
            return (coverage * Foreground.A + (1D - coverage) * Background.A) / 255D;
        }
    }

    /// <summary>The pattern as a PNG image that holds whole tiles.</summary>
    internal byte[] Tile {
        get {
            if (_tile != null) return _tile;
            OfficeGradientStop[] mix = { new(0D, Background), new(1D, Foreground) };
            var image = new OfficeRasterImage(TileSize, TileSize);
            for (int y = 0; y < TileSize; y++)
                for (int x = 0; x < TileSize; x++) image.SetPixel(x, y, OfficeRectangularGradient.ColorAt(mix, OfficePresetPatterns.GetCoverage(Pattern, x, y)));
            return _tile = OfficeRasterImageEncoder.Encode(image, OfficeImageExportFormat.Png);
        }
    }

    internal static OfficePresetPatternType ToPreset(OfficeChartHatchPattern hatch) => hatch switch {
        OfficeChartHatchPattern.Horizontal => OfficePresetPatternType.Horizontal,
        OfficeChartHatchPattern.Vertical => OfficePresetPatternType.Vertical,
        OfficeChartHatchPattern.ForwardDiagonal => OfficePresetPatternType.UpwardDiagonal,
        OfficeChartHatchPattern.BackwardDiagonal => OfficePresetPatternType.DownwardDiagonal,
        OfficeChartHatchPattern.Cross => OfficePresetPatternType.Cross,
        OfficeChartHatchPattern.DiagonalCross => OfficePresetPatternType.DiagonalCross,
        _ => OfficePresetPatternType.WideUpwardDiagonal
    };

    /// <summary>The public hatch with the look of the pattern, or null.</summary>
    internal OfficeChartHatchPattern? Hatch => Pattern switch {
        OfficePresetPatternType.Horizontal => OfficeChartHatchPattern.Horizontal,
        OfficePresetPatternType.Vertical => OfficeChartHatchPattern.Vertical,
        OfficePresetPatternType.UpwardDiagonal => OfficeChartHatchPattern.ForwardDiagonal,
        OfficePresetPatternType.DownwardDiagonal => OfficeChartHatchPattern.BackwardDiagonal,
        OfficePresetPatternType.Cross => OfficeChartHatchPattern.Cross,
        OfficePresetPatternType.DiagonalCross => OfficeChartHatchPattern.DiagonalCross,
        OfficePresetPatternType.WideUpwardDiagonal => OfficeChartHatchPattern.WideForwardDiagonal,
        _ => null
    };
}

/// <summary>How a gradient spreads from its focus.</summary>
internal enum OfficeChartGradientPath {
    Circle,
    Rectangle,
    /// <summary>Follows the outline of a rectangle or a pie slice; other shapes get circles.</summary>
    Shape
}

/// <summary>A gradient that spreads from a focus to the edges.</summary>
internal sealed class OfficeChartPathFill : OfficeChartFill {
    private readonly Dictionary<(int Columns, int Rows), byte[]> _rectangles = new();

    /// <param name="path">How the gradient spreads.</param>
    /// <param name="focus">The insets of the focus from the left, top, right and bottom edge, as parts of the shape.</param>
    /// <param name="tile">The insets of the box that the gradient fills, which is larger than the shape when they are negative.</param>
    /// <param name="stops">The colors from the focus outwards.</param>
    internal OfficeChartPathFill(OfficeChartGradientPath path, OfficeChartInsets focus, OfficeChartInsets tile, IReadOnlyList<OfficeGradientStop> stops) {
        Path = path;
        Focus = focus;
        Tile = tile;
        Stops = stops;
    }

    internal OfficeChartGradientPath Path { get; }
    internal OfficeChartInsets Focus { get; }
    internal OfficeChartInsets Tile { get; }
    internal IReadOnlyList<OfficeGradientStop> Stops { get; }

    internal double FocusX => (Focus.Left + 1D - Focus.Right) / 2D;
    internal double FocusY => (Focus.Top + 1D - Focus.Bottom) / 2D;
    internal bool IsOpaque => Stops.All(stop => stop.Color.A == 255);

    internal override OfficeColor? Color => Stops[0].Color;
    internal override OfficeColor? Base => Opaque(Stops[Stops.Count - 1].Color, IsOpaque);
    internal override double ShadowOpacity => Stops.Average(stop => stop.Color.A) / 255D;
    private protected override OfficeChartFill Invert() => new OfficeChartPathFill(Path, Focus, Tile, OfficeChartPointStyle.Reverse(Stops));

    /// <summary>The circles of the gradient in a shape of the given size. They stay round whatever its proportions, and the last one
    /// goes around the box of the gradient.</summary>
    internal OfficeRadialGradient CreateCircles(double width, double height) {
        double boxWidth = (1D - Tile.Left - Tile.Right) * width, boxHeight = (1D - Tile.Top - Tile.Bottom) * height;
        double radius = Math.Sqrt(boxWidth * boxWidth + boxHeight * boxHeight) / 2D;
        return new OfficeRadialGradient(FocusX, FocusY, 0D, 0D, (Tile.Left + 1D - Tile.Right) / 2D, (Tile.Top + 1D - Tile.Bottom) / 2D,
            radius / width, radius / height, Stops);
    }

    /// <summary>The rectangles of the gradient as an image to stretch over a shape. It has about two pixels per point, in steps, so that shapes
    /// of similar size share it and many small ones cost no more than a large one.</summary>
    internal byte[] GetRectangles(double width, double height) {
        (int Columns, int Rows) size = (Pixels(width), Pixels(height));
        lock (_rectangles) {
            if (!_rectangles.TryGetValue(size, out byte[]? image))
                _rectangles[size] = image = OfficeRectangularGradient.CreateImage(Stops, Focus.Left, Focus.Top, Focus.Right, Focus.Bottom, size.Columns, size.Rows);
            return image;
        }

        static int Pixels(double length) {
            int pixels = 8;
            while (pixels < 256 && pixels < length * 2D) pixels *= 2;
            return pixels;
        }
    }
}

/// <summary>Distances from the edges of a shape, as parts of its size.</summary>
internal readonly record struct OfficeChartInsets(double Left, double Top, double Right, double Bottom);

/// <summary>How the picture of a chart fill is repeated.</summary>
internal enum OfficeChartPictureLayout {
    Stretch,
    /// <summary>Whole pictures as wide as the bar, from the axis on.</summary>
    Stack,
    /// <summary>As <see cref="Stack"/>, each as long as a number of axis units.</summary>
    StackUnits,
    /// <summary>Pictures in their own size, aligned to the shape.</summary>
    Tile
}

/// <summary>A picture fill.</summary>
internal sealed class OfficeChartPictureFill : OfficeChartFill {
    internal OfficeChartPictureFill(OfficeChartPicture picture, OfficeChartPictureLayout layout) {
        Picture = picture;
        Layout = layout;
    }

    internal OfficeChartPicture Picture { get; }
    internal OfficeChartPictureLayout Layout { get; }
    internal double Opacity { get; init; } = 1D;

    /// <summary>The axis units that one stacked picture covers.</summary>
    internal double StackUnit { get; init; } = 1D;

    /// <summary>The size of a repeated picture in relation to its own size, and its place in points.</summary>
    internal double ScaleX { get; init; } = 1D;
    internal double ScaleY { get; init; } = 1D;
    internal double OffsetX { get; init; }
    internal double OffsetY { get; init; }

    /// <summary>The place of the first repeated picture: 0 at the left or top, 1 at the right or bottom.</summary>
    internal double AlignX { get; init; }
    internal double AlignY { get; init; }

    internal override OfficeColor? Color => null;
    internal override OfficeColor? Base => null;
}

/// <summary>The bytes of a picture, which every use shares, and its own size in points.</summary>
internal sealed class OfficeChartPicture {
    internal OfficeChartPicture(byte[] bytes, string contentType, double width, double height) {
        Bytes = bytes;
        ContentType = contentType;
        Width = width;
        Height = height;
    }

    internal byte[] Bytes { get; }
    internal string ContentType { get; }
    internal double Width { get; }
    internal double Height { get; }
}

/// <summary>Where the pictures on a bar start and how long an axis unit is.</summary>
internal readonly record struct OfficeChartBarFrame(bool Horizontal, bool FromEnd, double UnitLength);
