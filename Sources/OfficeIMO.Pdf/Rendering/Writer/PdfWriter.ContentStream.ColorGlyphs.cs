using System.Globalization;
using System.Text;
using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

/// <summary>One filled outline of a color glyph, as PDF path operators in font units.</summary>
internal readonly struct PdfColorGlyphLayer {
    internal PdfColorGlyphLayer(string path, OfficeColor color, bool foreground) {
        Path = path; Color = color; Foreground = foreground;
    }

    internal string Path { get; }
    internal OfficeColor Color { get; }
    /// <summary>Whether the layer paints with the text's own fill color.</summary>
    internal bool Foreground { get; }
}

/// <summary>Painted artwork of one glyph in a run that contains color glyphs: COLR layers, a picture or the plain outline.</summary>
internal sealed class PdfColorGlyphArt {
    internal PdfColorGlyphArt(int unitsPerEm, IReadOnlyList<PdfColorGlyphLayer> layers, Func<OfficeColor, OfficeBitmapGlyphImage?>? picture = null, bool isPlainOutline = false,
        Func<PdfColorGlyphArt?>? flattened = null) {
        Flattened = flattened;
        UnitsPerEm = unitsPerEm; Layers = layers; Picture = picture; IsPlainOutline = isPlainOutline;
    }

    internal int UnitsPerEm { get; }
    /// <summary>Whether this is an ordinary glyph's outline in a run that also has color glyphs.</summary>
    internal bool IsPlainOutline { get; }
    internal IReadOnlyList<PdfColorGlyphLayer> Layers { get; }
    /// <summary>Returns the PNG or drawing of the glyph for a text color, or null when the art is filled layers.</summary>
    internal Func<OfficeColor, OfficeBitmapGlyphImage?>? Picture { get; }
    /// <summary>Returns filled layers in place of the picture, for output without a page to hold it, or null for a PNG or SVG glyph.</summary>
    internal Func<PdfColorGlyphArt?>? Flattened { get; }

    internal static string ToPathOperators(List<List<OfficePoint>> contours) {
        var path = new StringBuilder();
        foreach (List<OfficePoint> contour in contours) {
            if (contour.Count == 0) continue;
            for (int index = 0; index < contour.Count; index++) {
                path.Append(Number(contour[index].X)).Append(' ').Append(Number(contour[index].Y))
                    .Append(index == 0 ? " m\n" : " l\n");
            }
            path.Append("h\n");
        }
        return path.ToString();
    }

    // Every added point checks the straight piece again, so a font with very long straight edges keeps a point of them now and then.
    private const int MaximumThinnedPoints = 64;

    /// <summary>Leaves out the points of a contour that lie within a distance of the straight piece between their neighbours, and rounds the others.</summary>
    internal static List<OfficePoint> Thin(List<OfficePoint> contour, double tolerance) {
        var kept = new List<OfficePoint>();
        void Keep(OfficePoint point) => kept.Add(new OfficePoint(OfficeRounding.Round(point.X, 0), OfficeRounding.Round(point.Y, 0)));
        for (int start = 0; start < contour.Count;) {
            Keep(contour[start]);
            int end = start + 1;
            while (end + 1 < contour.Count && end - start < MaximumThinnedPoints && IsStraight(start, end + 1)) end++;
            start = end;
        }
        return kept;

        bool IsStraight(int from, int to) {
            double x = contour[to].X - contour[from].X, y = contour[to].Y - contour[from].Y, square = x * x + y * y;
            for (int index = from + 1; index < to; index++) {
                double dx = contour[index].X - contour[from].X, dy = contour[index].Y - contour[from].Y;
                // The nearest place between the two points, so that a tip that reaches past one of them stays.
                double along = square > 0D ? Math.Max(0D, Math.Min(1D, (dx * x + dy * y) / square)) : 0D;
                dx -= along * x;
                dy -= along * y;
                if (dx * dx + dy * dy > tolerance * tolerance) return false;
            }
            return true;
        }
    }

    private static string Number(double value) => OfficeRounding.Round(value, 2).ToString("0.##", CultureInfo.InvariantCulture);
}

/// <summary>The page that content is written for: it gives glyph pictures and translucent layers their resources.</summary>
internal interface IColorGlyphPage {
    /// <summary>Registers a glyph picture drawn through the given image unit-square transform and returns the token that draws it.</summary>
    string? PlaceImage(OfficeBitmapGlyphImage image, OfficeTransform unitSquare);

    /// <summary>Returns the name of an ExtGState with this fill and stroke alpha, shared by every use of that alpha.</summary>
    string? AlphaState(double alpha);

    /// <summary>Returns the opaque color that a translucent one shows over the page background, or null when the page can hold transparency.</summary>
    OfficeColor? Flatten(OfficeColor color);
}

internal sealed partial class ContentStreamBuilder {
    private readonly struct DeferredGlyphArt {
        internal DeferredGlyphArt(double a, double b, double c, double d, double e, double f, PdfColorGlyphArt art, OfficeColor fill,
            double syntheticBoldStroke, double uprightC, double uprightE) {
            A = a; B = b; C = c; D = d; E = e; F = f; Art = art; Fill = fill; SyntheticBoldStroke = syntheticBoldStroke;
            UprightC = uprightC; UprightE = uprightE;
        }
        /// <summary>C and E without the slant of a synthetic style, which leaves PNG artwork upright.</summary>
        internal double UprightC { get; }
        internal double UprightE { get; }
        /// <summary>The synthetic-bold stroke width in glyph units, or 0 when the run is not synthetic bold.</summary>
        internal double SyntheticBoldStroke { get; }
        internal double A { get; }
        internal double B { get; }
        internal double C { get; }
        internal double D { get; }
        internal double E { get; }
        internal double F { get; }
        internal PdfColorGlyphArt Art { get; }
        internal OfficeColor Fill { get; }
    }

    // The page being written. The layout context and page assembly install it around page content.
    // Without one (annotation appearances), glyph pictures stay ordinary text and translucent layers paint opaque.
    [ThreadStatic] private static IColorGlyphPage? _colorGlyphPage;
    // 1 minus the opacity the enclosing content already applies, such as a translucent watermark's,
    // stored as the complement so the thread-static default means fully opaque.
    [ThreadStatic] private static double _colorGlyphAlphaComplement;

    /// <summary>Installs the page for this thread and returns the previous one, for the caller to restore.</summary>
    internal static IColorGlyphPage? ExchangeColorGlyphPage(IColorGlyphPage? page) {
        IColorGlyphPage? previous = _colorGlyphPage;
        _colorGlyphPage = page;
        return previous;
    }

    /// <summary>
    /// Scales translucent layer alpha by the opacity an enclosing graphics state already applies. An ExtGState
    /// <c>ca</c> replaces the current alpha rather than multiplying it, so a layer must carry the product.
    /// </summary>
    internal static IDisposable ScaleColorGlyphAlpha(double opacity) {
        double previous = _colorGlyphAlphaComplement;
        _colorGlyphAlphaComplement = 1D - Math.Max(0D, Math.Min(1D, opacity));
        return new AlphaScope(previous);
    }

    private sealed class AlphaScope : IDisposable {
        private readonly double _previous;
        internal AlphaScope(double previous) => _previous = previous;
        public void Dispose() => _colorGlyphAlphaComplement = _previous;
    }

    /// <summary>The skew, and the shift in points, that a synthetic style adds to the text matrix of the current run on an unrotated line.</summary>
    internal (double Skew, double Shift) SyntheticSlant { get; set; }

    private List<DeferredGlyphArt>? _deferredGlyphArt;
    private int _textRenderingMode;

    // A run with color glyphs is shown invisibly, so extraction keeps its glyph codes, ToUnicode
    // and ActualText, and every glyph's artwork is painted after the text object at the same pen.
    private bool TryQueueColorGlyphArt(PdfTextShowCommand command, double fontSize, double textRise) {
        IReadOnlyList<PdfColorGlyphArt?>? arts = command.ColorArt;
        // Bidi runs are written in segments, but their visual glyphs and advances still give each pen position.
        if (arts == null || !T._positionKnown || _textRenderingMode is 3 or 7 || command.SimpleFontKerning != null) return false;
        IReadOnlyList<PdfGlyphInfo>? glyphs = command.PositionedGlyphs ?? command.VisualGlyphs;
        if (glyphs == null || glyphs.Count != arts.Count || glyphs.Count != command.GlyphCount) return false;
        // A glyph picture needs a page to become an image of; without one the run keeps its ordinary glyphs.
        for (int index = 0; index < arts.Count; index++)
            if (arts[index]?.Picture != null && _colorGlyphPage == null) return false;
        double scale = T._textScale, pen = 0D;
        // Tracking is written as a TJ adjustment after each boundary glyph, as AppendPositionedGlyphs does.
        double tracking = (command.Tracking?.GetAdjustment(fontSize / command.FontMetricScale) ?? 0D)
            * fontSize / command.UnitsPerEm * (command.NegativeTracking ? -1D : 1D);
        _deferredGlyphArt ??= new List<DeferredGlyphArt>();
        for (int index = 0; index < glyphs.Count; index++) {
            PdfGlyphInfo glyph = glyphs[index];
            PdfColorGlyphArt? art = arts[index];
            if (art != null) {
                double unit = fontSize / art.UnitsPerEm;
                double x = (pen + glyph.OffsetX1000 * fontSize / 1000D) * scale;
                double y = textRise + glyph.OffsetY1000 * fontSize / 1000D;
                // Glyph space to text space, then through the tracked text matrix.
                double ga = unit * scale, gd = unit;
                _deferredGlyphArt.Add(new DeferredGlyphArt(
                    ga * T._textA, ga * T._textB, gd * T._textC, gd * T._textD,
                    x * T._textA + y * T._textC + T._textE, x * T._textB + y * T._textD + T._textF,
                    art, _paintFillColor, T._syntheticBold ? SyntheticBoldStrokeWidth(fontSize) * SyntheticBoldScale / unit : 0D,
                    gd * (T._textC - SyntheticSlant.Skew), x * T._textA + y * (T._textC - SyntheticSlant.Skew) + T._textE - SyntheticSlant.Shift));
            }
            pen += glyph.AdvanceWidth1000 * fontSize / 1000D + T._textCharacterSpacing
                + command.GetJustificationAdvance(index) / scale
                + (command.TrackingBoundaries?[index] == true ? tracking : 0D);
        }
        return true;
    }

    private StringBuilder AppendRgb(OfficeColor color) =>
        _sb.Append(F(color.R / 255D)).Append(' ').Append(F(color.G / 255D)).Append(' ').Append(F(color.B / 255D));

    /// <summary>Where each glyph painted as a shape is repeated, relative to its own place, or null to paint it once.</summary>
    internal IReadOnlyList<OfficePoint>? GlyphArtCopies { get; set; }

    /// <summary>Paints the outlines of text as shapes at the end of the text object, without any text that a reader could find.</summary>
    internal ContentStreamBuilder PaintGlyphOutlines(PdfTextShowCommand outlines, double fontSize, double textRise) {
        SyncTextState();
        TryQueueColorGlyphArt(outlines, fontSize, textRise);
        return this;
    }

    /// <summary>Paints outlines at the places and in the sizes that the device grid gave the glyphs of an upright line.</summary>
    internal ContentStreamBuilder PaintGlyphOutlines(IEnumerable<(PdfColorGlyphArt Art, double X, double FontSize)> glyphs, double textRise) {
        SyncTextState();
        _deferredGlyphArt ??= new List<DeferredGlyphArt>();
        foreach ((PdfColorGlyphArt art, double x, double size) in glyphs) {
            double unit = size / art.UnitsPerEm;
            _deferredGlyphArt.Add(new DeferredGlyphArt(unit * T._textScale, 0D, unit * T._textC, unit * T._textD,
                x + textRise * T._textC, textRise * T._textD + T._textF, art, _paintFillColor,
                T._syntheticBold ? SyntheticBoldStrokeWidth(size) * SyntheticBoldScale / unit : 0D, unit * T._textC, x + textRise * T._textC));
        }
        return this;
    }

    private void FlushDeferredGlyphArt() {
        if (_deferredGlyphArt == null || _deferredGlyphArt.Count == 0) return;
        foreach (DeferredGlyphArt item in _deferredGlyphArt) {
            if (GlyphArtCopies != null) {
                PaintGlyphCopies(item, GlyphArtCopies);
                continue;
            }
            if (item.Art.Picture != null) {
                if (item.Art.Picture(item.Fill) is not { } bitmap || bitmap.Drawing is { Elements.Count: 0 }) continue;
                double c = bitmap.Drawing == null ? item.UprightC : item.C, e = bitmap.Drawing == null ? item.UprightE : item.E;
                // The image's unit square through its glyph box and the full glyph matrix: rotation, skew and scale.
                var unitSquare = new OfficeTransform(item.A * bitmap.Width, item.B * bitmap.Width, c * bitmap.Height, item.D * bitmap.Height,
                    item.A * bitmap.Left + c * bitmap.Bottom + e, item.B * bitmap.Left + item.D * bitmap.Bottom + item.F);
                string? token = _colorGlyphPage?.PlaceImage(bitmap, unitSquare);
                if (token != null) _sb.Append(token);
                continue;
            }
            // Font units scale by size/unitsPerEm (about 0.005 to 0.05); keep that factor exact.
            _sb.Append("q\n").AppendPrecise(item.A).Append(' ').AppendPrecise(item.B).Append(' ')
                .AppendPrecise(item.C).Append(' ').AppendPrecise(item.D).Append(' ')
                .AppendPrecise(item.E).Append(' ').AppendPrecise(item.F).Append(" cm\n");
            bool painted = false;
            foreach (PdfColorGlyphLayer layer in item.Art.Layers) {
                // A text-color layer keeps its own paint alpha on top of the text fill's.
                OfficeColor color = layer.Foreground
                    ? OfficeColor.FromRgba(item.Fill.R, item.Fill.G, item.Fill.B, (byte)Math.Round(item.Fill.A * layer.Color.A / 255D))
                    : layer.Color;
                if (color.A == 0 || layer.Path.Length == 0) continue;
                // Only a layer with nothing of the glyph below it shows the background; another one stays translucent, so a
                // standard without transparency refuses the document rather than storing the wrong color.
                if (color.A < 255 && !painted && _colorGlyphPage?.Flatten(color) is { } opaque) color = opaque;
                painted = true;
                string? alphaState = color.A < 255
                    ? _colorGlyphPage?.AlphaState(color.A / 255D * (1D - _colorGlyphAlphaComplement)) : null;
                // An ordinary glyph in a synthetic-bold run is filled and stroked like the text it replaces.
                bool stroke = item.Art.IsPlainOutline && item.SyntheticBoldStroke > 0D;
                if (alphaState != null || stroke) _sb.Append("q\n");
                if (alphaState != null) _sb.Append('/').Append(alphaState).Append(" gs\n");
                AppendRgb(color).Append(" rg\n");
                if (stroke) {
                    AppendRgb(color).Append(" RG\n").AppendPrecise(item.SyntheticBoldStroke).Append(" w\n1 j\n[] 0 d\n");
                }
                _sb.Append(layer.Path).Append(stroke ? "B\n" : "f\n");
                if (alphaState != null || stroke) _sb.Append("Q\n");
            }
            _sb.Append("Q\n");
        }
        _deferredGlyphArt.Clear();
    }

    private void PaintGlyphCopies(DeferredGlyphArt item, IReadOnlyList<OfficePoint> copies) {
        string path = item.Art.Layers[0].Path;
        if (path.Length == 0) return;
        double alpha = item.Fill.A / 255D * (1D - _colorGlyphAlphaComplement);
        string? alphaState = alpha < 1D ? _colorGlyphPage?.AlphaState(alpha) : null;
        // The copies of one glyph stand together, so that their equal outlines compress well.
        foreach (OfficePoint copy in copies) {
            _sb.Append("q\n").AppendPrecise(item.A).Append(' ').AppendPrecise(item.B).Append(' ')
                .AppendPrecise(item.C).Append(' ').AppendPrecise(item.D).Append(' ')
                .AppendPrecise(item.E + copy.X).Append(' ').AppendPrecise(item.F + copy.Y).Append(" cm\n");
            if (alphaState != null) _sb.Append('/').Append(alphaState).Append(" gs\n");
            AppendRgb(item.Fill).Append(" rg\n");
            if (item.SyntheticBoldStroke > 0D)
                AppendRgb(item.Fill).Append(" RG\n").AppendPrecise(item.SyntheticBoldStroke).Append(" w\n1 j\n[] 0 d\n");
            _sb.Append(path).Append(item.SyntheticBoldStroke > 0D ? "B\nQ\n" : "f\nQ\n");
        }
    }
}
