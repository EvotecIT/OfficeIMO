using System.Globalization;
using System.Text;

namespace OfficeIMO.Drawing;

internal static partial class OfficeMetafileSvgConverter {
    private const uint PatternCopy = 0x00F00021, PatternInvert = 0x005A0049;

    /// <summary>A bitmap brush of at most 64 by 64 pixels.</summary>
    private sealed class MetafilePattern {
        internal MetafilePattern(int width, int height, int[] pixels, bool deviceColors) {
            Width = width; Height = height; Pixels = pixels; DeviceColors = deviceColors;
        }

        internal int Width { get; }
        internal int Height { get; }
        /// <summary>Colours, or zero and one for a monochrome pattern in the text and background colours.</summary>
        internal int[] Pixels { get; }
        internal bool DeviceColors { get; }
    }

    private readonly struct GradientStop {
        internal GradientStop(double offset, int color, double opacity) { Offset = offset; Color = color; Opacity = opacity; }
        internal double Offset { get; }
        internal int Color { get; }
        internal double Opacity { get; }
    }

    /// <summary>The colour and opacity a solid colour leaves on the page under a mix mode; <c>null</c> when nothing is drawn.</summary>
    /// <remarks>AND and OR depend on what is below. The result is exact over white for AND and over black for OR,
    /// and for the pure black and white both are normally used with.</remarks>
    private static (int Color, double Opacity)? Mix(SvgCanvas canvas, int color, int mode) {
        switch (mode) {
            case 11: return null;                          // R2_NOP
            case 1: return (0, 1);                         // R2_BLACK
            case 16: return (0xFFFFFF, 1);                 // R2_WHITE
            case 4: return (~color & 0xFFFFFF, 1);         // R2_NOTCOPYPEN
            case 9: return Darken(color);                  // R2_MASKPEN
            case 15: return Lighten(color);                // R2_MERGEPEN
            case 7 when color == 0: return null;           // R2_XORPEN with black
            case 10 when color == 0xFFFFFF: return null;   // R2_NOTXORPEN with white
            case 6:
            case 7:
            case 10:
                canvas.Omit("inverting raster mode");
                return null;
            default: return (canvas.Paint(color), 1);
        }
    }

    private static (int Color, double Opacity)? Darken(int color) {
        int red = color & 0xFF, green = color >> 8 & 0xFF, blue = color >> 16 & 0xFF;
        int alpha = 255 - Math.Min(red, Math.Min(green, blue));
        if (alpha == 0) return null;
        int Channel(int value) => (value - (255 - alpha)) * 255 / alpha;
        return (Channel(red) | Channel(green) << 8 | Channel(blue) << 16, alpha / 255D);
    }

    private static (int Color, double Opacity)? Lighten(int color) {
        int red = color & 0xFF, green = color >> 8 & 0xFF, blue = color >> 16 & 0xFF;
        int alpha = Math.Max(red, Math.Max(green, blue));
        if (alpha == 0) return null;
        return (red * 255 / alpha | green * 255 / alpha << 8 | blue * 255 / alpha << 16, alpha / 255D);
    }

    private static string? FillAttributes(SvgCanvas canvas, MetafileBrush brush, int mode) {
        string rule = canvas.State.PolyFillMode == 2 ? "nonzero" : "evenodd";
        string paint;
        if (brush.IsTiled) {
            if (mode == 11) return null;
            paint = " fill=\"" + TiledPaint(canvas, brush, mode) + '"';
        } else {
            if (Mix(canvas, brush.Color, mode) is not { } mixed) return null;
            paint = " fill=\"" + Color(mixed.Color) + '"' + OpacityAttribute("fill-opacity", mixed.Opacity);
        }
        return paint + " fill-rule=\"" + rule + '"';
    }

    private static string? StrokeAttributes(SvgCanvas canvas) {
        MetafilePen pen = canvas.State.Pen;
        if (pen.IsNull || Mix(canvas, pen.Color, canvas.State.ForegroundMix) is not { } mixed) return null;
        double width = pen.Cosmetic || pen.Width <= 0 ? canvas.Hairline : Math.Max(canvas.Hairline, pen.Width * canvas.LengthScale);
        double[]? dashes = pen.Dashes;
        double unit = pen.Dashes != null ? (pen.Cosmetic ? canvas.Hairline : canvas.LengthScale) : width;
        dashes ??= DashPattern(pen.Style & 0xF);
        int cap = pen.Style & 0xF00;
        int join = pen.Style & 0xF000;
        return StrokeMarkup(canvas, mixed.Color, mixed.Opacity, width,
            cap == 0x100 ? "square" : cap == 0x200 ? "butt" : "round",
            join == 0x1000 ? "bevel" : join == 0x2000 ? "miter" : "round", dashes, unit, 0);
    }

    /// <summary>The dash lengths of the dash, dot, dash-dot and dash-dot-dot styles in pen widths.</summary>
    private static double[]? DashPattern(int style) => style switch {
        1 => new double[] { 3, 1 },
        2 => new double[] { 1, 1 },
        3 => new double[] { 3, 1, 1, 1 },
        4 => new double[] { 3, 1, 1, 1, 1, 1 },
        _ => null
    };

    private static string StrokeMarkup(SvgCanvas canvas, int color, double opacity, double width, string cap, string join, double[]? dashes, double unit, double offset) {
        var attributes = new StringBuilder();
        attributes.Append(" stroke=\"").Append(Color(color)).Append('"').Append(OpacityAttribute("stroke-opacity", opacity));
        attributes.Append(" stroke-width=\"").Append(Number(width)).Append("\" stroke-linecap=\"").Append(cap)
            .Append("\" stroke-linejoin=\"").Append(join).Append('"');
        // Every line writes the dashes of its pen again; past the limit it is solid.
        if (dashes != null && canvas.TryChargePoints(dashes.Length) && dashes.Any(dash => dash * unit >= 0.001D)) {
            attributes.Append(" stroke-dasharray=\"").Append(string.Join(" ", dashes.Select(dash => Number(dash * unit)))).Append('"');
            if (offset != 0) attributes.Append(" stroke-dashoffset=\"").Append(Number(offset * unit)).Append('"');
        }
        return attributes.ToString();
    }

    private static string OpacityAttribute(string name, double opacity) =>
        opacity >= 1D ? string.Empty : " " + name + "=\"" + Number(Math.Max(0D, opacity)) + '"';

    private static void DrawPath(SvgCanvas canvas, string data, bool fill, bool stroke, bool line = false) {
        if (string.IsNullOrEmpty(data)) return;
        if (canvas.Path != null) {
            canvas.AppendPathData(data);
            return;
        }
        if (canvas.Muted) return;

        MetafileBrush brush = canvas.State.Brush;
        if (fill && !brush.IsNull) fill = !FillInverted(canvas, data, brush);
        bool stroked = stroke && !canvas.State.Pen.IsNull && canvas.State.ForegroundMix != 11;
        List<InvertedLayer>? parts = stroked ? canvas.PlaceStroke(data) : null;
        string? strokes = stroked ? StrokeAttributes(canvas) : null;
        if (!fill && strokes != null) {
            canvas.AddStroke(data, " fill=\"none\"" + strokes, line);
            if (parts != null) canvas.StrokeInParts(data, parts);
            return;
        }
        string? fills = fill && !brush.IsNull ? FillAttributes(canvas, brush, canvas.State.ForegroundMix) : null;
        if (fills == null && strokes == null) return;
        canvas.AddElement("<path d=\"" + data + "\"" + (fills ?? " fill=\"none\"") + (strokes ?? " stroke=\"none\"") + "/>");
    }

    /// <summary>Fills a shape that inverts the page or lies where the page is inverted.</summary>
    private static bool FillInverted(SvgCanvas canvas, string data, MetafileBrush brush) {
        int mode = canvas.State.ForegroundMix;
        if (!IsInverting(mode)) return canvas.TryFillInverted(data, canvas.State.PolyFillMode != 2, brush, mode);
        // XOR with black leaves the page as it is.
        if (!brush.IsTiled && InvertingColor(brush.Color, mode) == 0) return true;
        if (brush.IsTiled && mode == 10) {
            canvas.Omit("inverting raster mode");
            return true;
        }
        canvas.Invert("inverting raster mode", data, brush.IsTiled && mode == 7 ? ResolveBrush(canvas, brush) : new MetafileBrush { Color = InvertingColor(brush.Color, mode) });
        return true;
    }

    private static void FillPath(SvgCanvas canvas, string data, MetafileBrush brush) {
        if (brush.IsNull || canvas.Muted || data.Length == 0 || FillInverted(canvas, data, brush)) return;
        if (FillAttributes(canvas, brush, canvas.State.ForegroundMix) is { } fill)
            canvas.AddElement("<path d=\"" + data + "\"" + fill + " stroke=\"none\"/>");
    }

    private static void FillRectangle(SvgCanvas canvas, string pathData, int color) {
        if (!canvas.TryFillInverted(pathData, evenOdd: true, new MetafileBrush { Color = color }, 13))
            canvas.AddElement("<path d=\"" + pathData + "\" fill=\"" + Color(color) + "\" stroke=\"none\"/>");
    }

    /// <summary>Fills a rectangle with a raster operation that uses the brush and the page but no source bitmap.</summary>
    private static void FillByOperation(SvgCanvas canvas, double x, double y, double width, double height, uint operation) {
        MetafileBrush brush = canvas.State.Brush;
        if (width == 0 || height == 0 || canvas.Muted) return;
        string path = MappedRectanglePath(canvas, x, y, x + width, y + height);
        switch (operation) {
            case PatternCopy: Fill(brush, 13); break;
            case 0x00000042: FillRectangle(canvas, path, 0); break;
            case 0x00FF0062: FillRectangle(canvas, path, 0xFFFFFF); break;
            case 0x00AA0029: break;                        // DSTCOPY leaves the page as it is.
            case 0x00A000C9: Fill(brush, 9); break;        // Brush AND page
            case 0x00FA0089: Fill(brush, 15); break;       // Brush OR page
            case PatternInvert:
                if (!brush.IsNull) canvas.Invert("PATINVERT", path, ResolveBrush(canvas, brush));
                break;
            case 0x00550009: canvas.Invert("DSTINVERT", path, new MetafileBrush { Color = 0xFFFFFF }); break;
            default: canvas.Omit(OperationName(operation)); break;
        }

        void Fill(MetafileBrush with, int mode) {
            if (with.IsNull || canvas.TryFillInverted(path, evenOdd: true, with, mode)) return;
            if (FillAttributes(canvas, with, mode) is { } fill) canvas.AddElement("<path d=\"" + path + "\"" + fill + " stroke=\"none\"/>");
        }
    }

    private static string OperationName(uint operation) =>
        "raster operation 0x" + (operation >> 16 & 0xFF).ToString("X2", CultureInfo.InvariantCulture);

    private static bool SameBrush(MetafileBrush first, MetafileBrush second) =>
        first.IsNull == second.IsNull && first.Color == second.Color && first.Hatch == second.Hatch &&
        (first.Pattern == null ? second.Pattern == null : second.Pattern != null && first.Pattern.Width == second.Pattern.Width && first.Pattern.Pixels.SequenceEqual(second.Pattern.Pixels));

    /// <summary>Fixes the text and background colours a monochrome pattern takes at this point.</summary>
    private static MetafileBrush ResolveBrush(SvgCanvas canvas, MetafileBrush brush) {
        if (brush.Pattern is not { } pattern) return brush;
        // Every use reads the whole pattern; past the limit it is a plain gray.
        if (!canvas.TryChargeBitmap(pattern.Pixels.Length, 0)) return new MetafileBrush { Color = 0x808080 };
        if (!pattern.DeviceColors) return brush;
        int text = canvas.State.TextColor, background = canvas.State.BackgroundColor;
        return new MetafileBrush {
            Pattern = new MetafilePattern(pattern.Width, pattern.Height, pattern.Pixels.Select(bit => bit == 0 ? text : background).ToArray(), deviceColors: false)
        };
    }

    private static MetafileBrush ReadPatternBrush(SvgCanvas canvas, byte[] data, int info, int infoSize, int bits, int bitsSize, int end, bool deviceColors, int usage = 0) {
        var gray = new MetafileBrush { Color = 0x808080 };
        if (infoSize < 40 || bitsSize <= 0 || info < 0 || bits < 0 || info > end - infoSize || bits > end - bitsSize) return gray;
        int width = ReadInt32(data, info + 4), height = ReadInt32(data, info + 8), depth = ReadUInt16(data, info + 14);
        bool topDown = height < 0;
        if (width is < 1 or > 64 || height is 0 or < -64 or > 64) return gray;
        height = Math.Abs(height);
        var pixels = new int[width * height];
        if (depth == 1 && deviceColors) {
            int stride = (width + 31) / 32 * 4;
            if ((long)stride * height > bitsSize) return gray;
            for (int y = 0; y < height; y++) {
                int row = bits + (topDown ? y : height - 1 - y) * stride;
                for (int x = 0; x < width; x++) pixels[y * width + x] = data[row + x / 8] >> 7 - x % 8 & 1;
            }
            return new MetafileBrush { Pattern = new MetafilePattern(width, height, pixels, deviceColors: true) };
        }
        if (deviceColors && usage == 0 || DecodeBitmap(canvas, ResolvePalette(canvas, new BitmapSource(data, info, infoSize, bits, bitsSize), usage)) is not { } raster) return gray;
        for (int index = 0; index < pixels.Length; index++) {
            OfficeColor color = raster.GetPixel(index % width, index / width);
            pixels[index] = color.R | color.G << 8 | color.B << 16;
        }
        return new MetafileBrush { Pattern = new MetafilePattern(width, height, pixels, deviceColors: false) };
    }

    /// <summary>The colour a tiled brush has from a distance.</summary>
    private static int AverageColor(SvgCanvas canvas, MetafileBrush brush) {
        if (brush.Pattern == null) return brush.Hatch >= 0 && canvas.State.BackgroundMode == 2 ? Blend(brush.Color, canvas.State.BackgroundColor, 0.25D) : brush.Color;
        long red = 0, green = 0, blue = 0;
        if (ResolveBrush(canvas, brush).Pattern is not { } pattern) return 0x808080;
        int[] pixels = pattern.Pixels;
        foreach (int pixel in pixels) {
            red += pixel & 0xFF;
            green += pixel >> 8 & 0xFF;
            blue += pixel >> 16 & 0xFF;
        }
        return (int)(red / pixels.Length) | (int)(green / pixels.Length) << 8 | (int)(blue / pixels.Length) << 16;
    }

    private static int Blend(int over, int under, double amount) {
        int Channel(int shift) => (int)Math.Round((over >> shift & 0xFF) * amount + (under >> shift & 0xFF) * (1D - amount)) << shift;
        return Channel(0) | Channel(8) | Channel(16);
    }

    private static string TiledPaint(SvgCanvas canvas, MetafileBrush brush, int mode) {
        // Under AND and OR the lines of a hatch must not lie over its background.
        if (brush.Pattern == null && mode is 9 or 15 && canvas.State.BackgroundMode == 2) brush = HatchPattern(brush, canvas.State.BackgroundColor);
        MetafilePattern? pattern = brush.Pattern;
        int columns = pattern?.Width ?? 8, rows = pattern?.Height ?? 8;
        MetafilePattern? resolved = pattern == null ? null : ResolveBrush(canvas, brush).Pattern;
        if (pattern != null && (resolved == null || pattern.Pixels.All(pixel => pixel == pattern.Pixels[0])) || !canvas.TryChargePattern())
            return Shade(AverageColor(canvas, brush)) is { Opacity: >= 1D } plain ? Color(plain.Color) : AddTile(1D, 1D, Cell(0, 0, 1D, 1D, AverageColor(canvas, brush)));
        // Pattern pixels follow the device grid; a large page takes larger ones so the tiles stay countable.
        double pixel = Math.Max(canvas.Hairline, Math.Sqrt(canvas.ViewWidth * canvas.ViewHeight / (6000D * columns * rows)));
        double width = columns * pixel, height = rows * pixel;
        var tile = new StringBuilder();
        if (pattern != null) {
            int[] pixels = resolved!.Pixels;
            int background = pixels.GroupBy(value => value).OrderByDescending(group => group.Count()).First().Key;
            // Under AND and OR the colours of the tile let the page through, so none may lie over another.
            bool layered = pixels.Distinct().All(value => Shade(value) is { Opacity: >= 1D });
            if (layered) tile.Append(Cell(0, 0, width, height, background));
            foreach (IGrouping<int, int> color in Enumerable.Range(0, pixels.Length).Where(index => !layered || pixels[index] != background).GroupBy(index => pixels[index])) {
                if (Shade(color.Key) is not { } shade) continue;
                tile.Append("<path fill=\"").Append(Color(shade.Color)).Append('"').Append(OpacityAttribute("fill-opacity", shade.Opacity)).Append(" d=\"");
                foreach (int index in color) {
                    double left = index % columns * pixel, top = index / columns * pixel;
                    tile.Append(RectanglePath(left, top, left + pixel, top + pixel));
                }
                tile.Append("\"/>");
            }
        } else {
            if (canvas.State.BackgroundMode == 2) tile.Append(Cell(0, 0, width, height, canvas.State.BackgroundColor));
            if (Shade(brush.Color) is { } line) tile.Append(HatchLines(brush.Hatch, width, pixel, Color(line.Color), OpacityAttribute("stroke-opacity", line.Opacity)));
        }
        return AddTile(width, height, tile.ToString());

        (int Color, double Opacity)? Shade(int color) => mode == 9 ? Darken(color) : mode == 15 ? Lighten(color) : (color, 1D);

        string Cell(double x, double y, double cellWidth, double cellHeight, int color) => Shade(color) is not { } shade ? string.Empty :
            "<rect x=\"" + Number(x) + "\" y=\"" + Number(y) + "\" width=\"" + Number(cellWidth) + "\" height=\"" + Number(cellHeight) + "\" fill=\"" + Color(shade.Color) + "\"" +
            OpacityAttribute("fill-opacity", shade.Opacity) + "/>";

        string AddTile(double tileWidth, double tileHeight, string content) => "url(#" + AddPattern(canvas, tileWidth, tileHeight, content) + ")";
    }

    /// <summary>The six standard hatch styles as pixels.</summary>
    private static MetafileBrush HatchPattern(MetafileBrush brush, int background) {
        var pixels = new int[64];
        for (int index = 0; index < pixels.Length; index++) {
            int x = index % 8, y = index / 8;
            bool line = brush.Hatch switch { 0 => y == 4, 1 => x == 4, 2 => x == y, 3 => x + y == 7, 4 => x == 4 || y == 4, _ => x == y || x + y == 7 };
            pixels[index] = line ? brush.Color : background;
        }
        return new MetafileBrush { Color = brush.Color, Pattern = new MetafilePattern(8, 8, pixels, deviceColors: false) };
    }

    private static string AddPattern(SvgCanvas canvas, double width, double height, string tile) =>
        canvas.AddDefinition(id => "<pattern id=\"" + id + "\" patternUnits=\"userSpaceOnUse\" width=\"" + Number(width) + "\" height=\"" + Number(height) +
            "\">" + tile + "</pattern>\n");

    /// <summary>The lines of the six standard hatch styles in a square tile.</summary>
    private static string HatchLines(int style, double size, double lineWidth, string color, string opacity) {
        string full = Number(size), half = Number(size / 2D);
        string data = style switch {
            0 => "M0 " + half + "H" + full,
            1 => "M" + half + " 0V" + full,
            2 => "M0 0L" + full + " " + full,
            3 => "M0 " + full + "L" + full + " 0",
            4 => "M0 " + half + "H" + full + "M" + half + " 0V" + full,
            _ => "M0 0L" + full + " " + full + "M0 " + full + "L" + full + " 0"
        };
        return "<path d=\"" + data + "\" fill=\"none\" stroke=\"" + color + "\"" + opacity + " stroke-width=\"" + Number(lineWidth) + "\"/>";
    }

    private static string LinearGradient(string id, double x1, double y1, double x2, double y2, string spread, IEnumerable<GradientStop> stops) =>
        "<linearGradient id=\"" + id + "\" gradientUnits=\"userSpaceOnUse\" x1=\"" + Number(x1) + "\" y1=\"" + Number(y1) + "\" x2=\"" + Number(x2) +
        "\" y2=\"" + Number(y2) + "\" spreadMethod=\"" + spread + "\">" + GradientStops(stops) + "</linearGradient>\n";

    private static string GradientStops(IEnumerable<GradientStop> stops) {
        var markup = new StringBuilder();
        GradientStop[] all = stops.ToArray();
        int count = Math.Min(all.Length, MaximumGradientStops);
        for (int index = 0; index < count; index++) {
            // A bell-shaped blend has more steps than an SVG gradient may have. The ends stay.
            GradientStop stop = count == all.Length ? all[index] : all[(int)((long)index * (all.Length - 1) / (count - 1))];
            markup.Append("<stop offset=\"").Append(Number(stop.Offset)).Append("\" stop-color=\"").Append(Color(stop.Color)).Append('"')
                .Append(OpacityAttribute("stop-opacity", stop.Opacity)).Append("/>");
        }
        return markup.ToString();
    }

    private enum ArcKind { Arc, Chord, Pie, ArcTo }

    /// <summary>Draws an arc of the ellipse in a rectangle between the rays through two points.</summary>
    private static void DrawArc(SvgCanvas canvas, double left, double top, double right, double bottom,
        double startX, double startY, double endX, double endY, ArcKind kind) {
        double cx = (left + right) / 2D, cy = (top + bottom) / 2D;
        double rx = Math.Abs(right - left) / 2D, ry = Math.Abs(bottom - top) / 2D;
        if (rx <= 0 || ry <= 0) return;
        double start = Math.Atan2((startY - cy) / ry, (startX - cx) / rx);
        double end = Math.Atan2((endY - cy) / ry, (endX - cx) / rx);
        // Arcs run counter-clockwise on the page by default. Angles grow clockwise while y points down.
        Matrix transform = canvas.Transform;
        bool flipped = transform.M11 * transform.M22 - transform.M12 * transform.M21 < 0;
        bool increasing = canvas.State.ArcDirection == 2 != flipped;
        double sweep = end - start;
        if (increasing) { while (sweep <= 1e-9) sweep += 2D * Math.PI; } else { while (sweep >= -1e-9) sweep -= 2D * Math.PI; }
        DrawArcPath(canvas, cx, cy, rx, ry, start, sweep, kind);
    }

    private static double ClampSweep(double sweep) => Math.Max(-2D * Math.PI, Math.Min(2D * Math.PI, sweep));

    private static void DrawArcPath(SvgCanvas canvas, double cx, double cy, double rx, double ry, double start, double sweep, ArcKind kind) {
        string path = ArcPath(canvas, cx, cy, rx, ry, start, sweep, kind == ArcKind.ArcTo ? "L" : "M");
        if (kind == ArcKind.ArcTo) {
            if (canvas.Path == null) path = PolyPath(canvas, new[] { canvas.State.Position }, close: false) + path;
            canvas.State.Position = (cx + rx * Math.Cos(start + sweep), cy + ry * Math.Sin(start + sweep));
        } else if (kind == ArcKind.Pie) {
            path += PolyPath(canvas, new[] { (cx, cy) }, close: true, startCommand: "L");
        } else if (kind == ArcKind.Chord) {
            path += "Z";
        }
        bool closed = kind is ArcKind.Pie or ArcKind.Chord;
        DrawPath(canvas, path, fill: closed, stroke: true);
    }

    /// <summary>An elliptical arc as Bezier curves of at most a quarter turn each.</summary>
    private static string ArcPath(SvgCanvas canvas, double cx, double cy, double rx, double ry, double start, double sweep, string startCommand) {
        int parts = Math.Max(1, (int)Math.Ceiling(Math.Abs(sweep) / (Math.PI / 2D) - 1e-9));
        double step = sweep / parts, handle = 4D / 3D * Math.Tan(step / 4D);
        (double X, double Y) At(double angle) => (cx + rx * Math.Cos(angle), cy + ry * Math.Sin(angle));
        var points = new List<(double X, double Y)> { At(start) };
        for (int part = 0; part < parts; part++) {
            double from = start + part * step, to = from + step;
            (double x1, double y1) = At(from);
            (double x2, double y2) = At(to);
            points.Add((x1 - handle * rx * Math.Sin(from), y1 + handle * ry * Math.Cos(from)));
            points.Add((x2 + handle * rx * Math.Sin(to), y2 - handle * ry * Math.Cos(to)));
            points.Add((x2, y2));
        }
        return PolyPath(canvas, new[] { points[0] }, close: false, startCommand) + BezierPath(canvas, points, 1);
    }
}
