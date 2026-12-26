using System.Globalization;
using OfficeIMO.Core.Internal;
using System.Text;
using System.Threading;

namespace OfficeIMO.Drawing;

/// <summary>
/// Converts Windows metafiles (EMF and WMF) into SVG so vector pipelines can draw them.
/// </summary>
/// <remarks>
/// The converter plays the drawing records of the metafile into one SVG document in the metafile's device space:
/// paths, shapes, text, clipping and device-independent bitmaps. Records that do not change the picture (palettes,
/// colour management, comments, EMF+ records) are skipped, so a dual EMF+ file is drawn from its EMF records. Raster
/// operations other than a plain copy are left out. A metafile without drawing records, or one the converter cannot
/// read, is not converted.
/// </remarks>
internal static partial class OfficeMetafileSvgConverter {
    private const int MaximumRecordCount = 2_000_000;
    private const int MaximumSvgCharacters = 64 * 1024 * 1024;
    // Embedded bitmaps of one picture together. A few kilobytes can declare a bitmap of the largest accepted size,
    // and every record can repeat it.
    private const long MaximumBitmapWork = 8 * OfficeRasterGuards.MaxPixels;
    // The SVG drawing reader rejects a document whose elements nest deeper than 64 levels below the root.
    private const int SvgReaderNestingDepth = 64;
    // The deepest element markup nests one level: a cropped bitmap is an inner svg around its image.
    private const int ElementNestingDepth = 1;
    // Deeper intersections keep the current clip, so each element carries a bounded number of clip groups and the
    // deepest element still fits under the reader's nesting limit.
    private const int MaximumClipDepth = SvgReaderNestingDepth - ElementNestingDepth;
    // The root element, its attributes and the definitions wrapper written around the collected output.
    private const int SvgFrameCharacters = 512;

    /// <summary>Converts EMF or WMF bytes to UTF-8 SVG bytes.</summary>
    /// <returns><c>true</c> when the data is a metafile that drew at least one element.</returns>
    internal static bool TryConvert(byte[]? data, out byte[] svg, CancellationToken cancellationToken = default) =>
        TryConvert(data, out svg, out _, cancellationToken);

    /// <summary>Converts EMF or WMF bytes to UTF-8 SVG bytes and reports whether every drawing record was drawn.</summary>
    /// <param name="data">The metafile bytes.</param>
    /// <param name="svg">The SVG bytes, or an empty array when the metafile is not converted.</param>
    /// <param name="complete"><c>false</c> when the metafile holds drawing records the converter does not draw (arcs, pies,
    /// regions, gradients and similar), so the SVG shows only part of the picture.</param>
    /// <param name="cancellationToken">Cancels a long conversion.</param>
    /// <returns><c>true</c> when the data is a metafile that drew at least one element.</returns>
    internal static bool TryConvert(byte[]? data, out byte[] svg, out bool complete, CancellationToken cancellationToken = default) {
        svg = Array.Empty<byte>();
        complete = false;
        if (data == null) return false;
        bool emf = IsEmf(data);
        if (!emf && !IsWmf(data)) return false;
        string? text;
        try {
            text = emf ? ConvertEmf(data, out complete, cancellationToken) : ConvertWmf(data, out complete, cancellationToken);
        } catch (Exception exception) when (exception is InvalidDataException or OverflowException or ArgumentException or IndexOutOfRangeException) {
            // A malformed record leaves the picture unconverted instead of failing the document.
            return false;
        }

        if (text == null) return false;
        svg = Encoding.UTF8.GetBytes(text);
        return true;
    }

    /// <summary>Whether the bytes start with an EMF header record.</summary>
    internal static bool IsMetafile(byte[]? data) => data != null && (IsEmf(data) || IsWmf(data));

    private static bool IsEmf(byte[] data) =>
        data.Length >= 88 && ReadUInt32(data, 0) == 1 && ReadUInt32(data, 40) == 0x464D4520;

    private static bool IsWmf(byte[] data) {
        if (data.Length >= 40 && ReadUInt32(data, 0) == 0x9AC6CDD7) return true;
        return data.Length >= 18 && ReadUInt16(data, 0) is 1 or 2 && ReadUInt16(data, 2) == 9 && ReadUInt16(data, 4) is 0x0100 or 0x0300;
    }

    private static uint ReadUInt32(byte[] data, int offset) {
        if (offset < 0 || offset > data.Length - 4) throw new InvalidDataException("The metafile ends inside a record.");
        return (uint)(data[offset] | data[offset + 1] << 8 | data[offset + 2] << 16 | data[offset + 3] << 24);
    }

    private static int ReadInt32(byte[] data, int offset) => unchecked((int)ReadUInt32(data, offset));

    private static ushort ReadUInt16(byte[] data, int offset) {
        if (offset < 0 || offset > data.Length - 2) throw new InvalidDataException("The metafile ends inside a record.");
        return (ushort)(data[offset] | data[offset + 1] << 8);
    }

    private static short ReadInt16(byte[] data, int offset) => unchecked((short)ReadUInt16(data, offset));

    private static float ReadSingle(byte[] data, int offset) {
        uint bits = ReadUInt32(data, offset);
        float value = BitConverter.ToSingle(BitConverter.GetBytes(bits), 0);
        return float.IsNaN(value) || float.IsInfinity(value) ? 0F : value;
    }

    /// <summary>A 2D affine transform: x' = M11·x + M21·y + Dx, y' = M12·x + M22·y + Dy.</summary>
    private readonly struct Matrix {
        internal Matrix(double m11, double m12, double m21, double m22, double dx, double dy) {
            M11 = m11; M12 = m12; M21 = m21; M22 = m22; Dx = dx; Dy = dy;
        }

        internal double M11 { get; }
        internal double M12 { get; }
        internal double M21 { get; }
        internal double M22 { get; }
        internal double Dx { get; }
        internal double Dy { get; }

        internal static Matrix Identity => new(1, 0, 0, 1, 0, 0);

        internal (double X, double Y) Apply(double x, double y) => (M11 * x + M21 * y + Dx, M12 * x + M22 * y + Dy);

        /// <summary>The transform that applies <paramref name="first"/> and then <paramref name="second"/>.</summary>
        internal static Matrix Then(Matrix first, Matrix second) => new(
            first.M11 * second.M11 + first.M12 * second.M21,
            first.M11 * second.M12 + first.M12 * second.M22,
            first.M21 * second.M11 + first.M22 * second.M21,
            first.M21 * second.M12 + first.M22 * second.M22,
            first.Dx * second.M11 + first.Dy * second.M21 + second.Dx,
            first.Dx * second.M12 + first.Dy * second.M22 + second.Dy);
    }

    private sealed class MetafilePen {
        internal int Color { get; set; }
        internal int Style { get; set; }
        internal double Width { get; set; }
        internal bool Cosmetic { get; set; }
        internal bool IsNull => (Style & 0xF) == 5;
    }

    private sealed class MetafileBrush {
        internal int Color { get; set; }
        internal bool IsNull { get; set; }
    }

    private sealed class MetafileFont {
        internal double Height { get; set; }
        /// <summary>The average character width in logical units; zero lets the font choose.</summary>
        internal double Width { get; set; }
        internal int Escapement { get; set; }
        internal int Weight { get; set; }
        internal bool Italic { get; set; }
        internal bool Underline { get; set; }
        internal bool StrikeOut { get; set; }
        internal int Charset { get; set; }
        internal string FaceName { get; set; } = "Arial";
    }

    /// <summary>The device context state that SaveDC and RestoreDC keep.</summary>
    private sealed class DeviceContext {
        internal MetafilePen Pen { get; set; } = new() { Color = 0, Style = 0, Width = 0, Cosmetic = true };
        internal MetafileBrush Brush { get; set; } = new() { Color = 0xFFFFFF };
        internal MetafileFont Font { get; set; } = new() { Height = 12 };
        internal int TextColor { get; set; }
        internal int BackgroundColor { get; set; } = 0xFFFFFF;
        internal int BackgroundMode { get; set; } = 2;
        internal int TextAlign { get; set; }
        internal int PolyFillMode { get; set; } = 1;
        // R2_NOP (11) leaves the destination unchanged, so shapes drawn under it are invisible.
        internal int ForegroundMix { get; set; } = 13;
        internal int MapMode { get; set; } = 1;
        internal (double X, double Y) WindowOrigin { get; set; }
        internal (double X, double Y) WindowExtent { get; set; } = (1, 1);
        internal (double X, double Y) ViewportOrigin { get; set; }
        internal (double X, double Y) ViewportExtent { get; set; } = (1, 1);
        internal Matrix World { get; set; } = Matrix.Identity;
        // Space-separated clip ids, outermost first; an intersection adds one more clipped group around each element.
        internal string? ClipIds { get; set; }
        internal int ClipDepth { get; set; }
        internal (double Left, double Top, double Right, double Bottom)? ClipRectangle { get; set; }
        internal (double X, double Y) Position { get; set; }

        internal DeviceContext Clone() => (DeviceContext)MemberwiseClone();
    }

    /// <summary>Collects SVG output for one metafile in device coordinates.</summary>
    private sealed class SvgCanvas {
        private readonly StringBuilder _definitions = new();
        private readonly StringBuilder _body = new();
        private readonly Stack<DeviceContext> _saved = new();
        private int _clipCount;
        private int _elementCount;
        private long _outputCharacters = SvgFrameCharacters;
        private long _bitmapWork;

        internal SvgCanvas(double pixelsPerMillimeterX, double pixelsPerMillimeterY) {
            PixelsPerMillimeterX = pixelsPerMillimeterX > 0 ? pixelsPerMillimeterX : 96D / 25.4D;
            PixelsPerMillimeterY = pixelsPerMillimeterY > 0 ? pixelsPerMillimeterY : 96D / 25.4D;
        }

        internal DeviceContext State { get; private set; } = new();
        internal double PixelsPerMillimeterX { get; }
        internal double PixelsPerMillimeterY { get; }
        internal Dictionary<int, object> Objects { get; } = new();
        internal StringBuilder? Path { get; private set; }
        internal bool HasContent => _elementCount > 0;

        /// <summary>Set when a drawing record was skipped because the converter does not draw it.</summary>
        internal bool SkippedDrawing { get; set; }

        /// <summary>Maps device coordinates for a format whose logical space is placed by its own frame (WMF).</summary>
        internal Func<(double X, double Y), (double X, double Y)>? PageMapping { get; set; }

        internal void Save() => _saved.Push(State.Clone());

        internal void Restore(int relative) {
            if (_saved.Count == 0) return;
            int count = relative < 0 ? -relative : Math.Max(1, _saved.Count - relative + 1);
            DeviceContext? state = null;
            for (int index = 0; index < count && _saved.Count > 0; index++) state = _saved.Pop();
            if (state != null) State = state;
        }

        internal Matrix Transform {
            get {
                DeviceContext state = State;
                (double sx, double sy) = PageScale(state);
                var page = new Matrix(sx, 0, 0, sy,
                    state.ViewportOrigin.X - state.WindowOrigin.X * sx,
                    state.ViewportOrigin.Y - state.WindowOrigin.Y * sy);
                return Matrix.Then(state.World, page);
            }
        }

        private (double X, double Y) PageScale(DeviceContext state) {
            switch (state.MapMode) {
                case 2: return (PixelsPerMillimeterX / 10D, -PixelsPerMillimeterY / 10D);
                case 3: return (PixelsPerMillimeterX / 100D, -PixelsPerMillimeterY / 100D);
                case 4: return (PixelsPerMillimeterX * 0.254D, -PixelsPerMillimeterY * 0.254D);
                case 5: return (PixelsPerMillimeterX * 0.0254D, -PixelsPerMillimeterY * 0.0254D);
                case 6: return (PixelsPerMillimeterX * 25.4D / 1440D, -PixelsPerMillimeterY * 25.4D / 1440D);
                case 7:
                case 8: {
                    double sx = state.WindowExtent.X == 0 ? 1 : state.ViewportExtent.X / state.WindowExtent.X;
                    double sy = state.WindowExtent.Y == 0 ? 1 : state.ViewportExtent.Y / state.WindowExtent.Y;
                    if (state.MapMode == 7) {
                        double scale = Math.Min(Math.Abs(sx), Math.Abs(sy));
                        sx = Math.Sign(sx == 0 ? 1 : sx) * scale;
                        sy = Math.Sign(sy == 0 ? 1 : sy) * scale;
                    }
                    return (sx, sy);
                }
                default: return (1, 1);
            }
        }

        internal (double X, double Y) Map(double x, double y) {
            (double X, double Y) point = Transform.Apply(x, y);
            return PageMapping != null ? PageMapping(point) : point;
        }

        /// <summary>The device length of one logical unit, averaged over both axes.</summary>
        internal double LengthScale {
            get {
                (double x0, double y0) = Map(0, 0);
                (double x1, double y1) = Map(1, 0);
                (double x2, double y2) = Map(0, 1);
                double det = Math.Abs((x1 - x0) * (y2 - y0) - (y1 - y0) * (x2 - x0));
                return det > 0 ? Math.Sqrt(det) : 1;
            }
        }

        internal void BeginPath() => Path = new StringBuilder();

        internal string? EndPath() {
            string? path = Path?.ToString();
            Path = null;
            return path;
        }

        internal string? LastPath { get; set; }

        internal void AppendPathData(string data) {
            if (Path == null || data.Length == 0) return;
            // A path bracket opened after MOVETO starts its first line or curve at the current position.
            if (Path.Length == 0 && data[0] is 'L' or 'C') {
                (double x, double y) = Map(State.Position.X, State.Position.Y);
                Path.Append('M').Append(Number(x)).Append(' ').Append(Number(y));
            }
            Path.Append(data);
        }

        /// <summary>Counts the pixels and stored bytes of one bitmap before it is decoded.</summary>
        internal bool TryChargeBitmap(long pixels, long bytes) {
            if (pixels > MaximumBitmapWork - _bitmapWork - bytes) {
                SkippedDrawing = true;
                return false;
            }
            _bitmapWork += pixels + bytes;
            return true;
        }

        /// <summary>Counts output against the SVG budget before it is appended.</summary>
        private void Charge(long characters) {
            _outputCharacters += characters;
            if (_outputCharacters > MaximumSvgCharacters) throw new InvalidDataException("The metafile is too large to convert.");
        }

        internal void AddElement(string element) {
            string? clipIds = State.ClipIds;
            int depth = clipIds == null ? 0 : State.ClipDepth;
            // Each clip adds '<g clip-path="url(#' + id + ')">' and '</g>'; the ids and their separators make up the id string.
            Charge(element.Length + 1L + (clipIds == null ? 0 : clipIds.Length - (depth - 1) + depth * 26L));
            string[] clips = clipIds?.Split(' ') ?? Array.Empty<string>();
            foreach (string clip in clips) _body.Append("<g clip-path=\"url(#").Append(clip).Append(")\">");
            _body.Append(element);
            for (int index = 0; index < clips.Length; index++) _body.Append("</g>");
            _body.Append('\n');
            _elementCount++;
        }

        internal void IntersectClip(string pathData, (double Left, double Top, double Right, double Bottom)? rectangle, bool evenOdd = false) {
            if (rectangle is { } next && State.ClipRectangle is { } current) {
                double left = Math.Max(current.Left, next.Left), top = Math.Max(current.Top, next.Top);
                double right = Math.Min(current.Right, next.Right), bottom = Math.Min(current.Bottom, next.Bottom);
                if (right < left) right = left;
                if (bottom < top) bottom = top;
                SetClip(RectanglePath(left, top, right, bottom), (left, top, right, bottom), nested: false);
                return;
            }

            SetClip(pathData, State.ClipIds == null ? rectangle : null, nested: State.ClipIds != null, evenOdd);
        }

        internal void SetClip(string? pathData, (double Left, double Top, double Right, double Bottom)? rectangle, bool nested, bool evenOdd = false) {
            if (pathData == null) {
                State.ClipIds = null;
                State.ClipDepth = 0;
                State.ClipRectangle = null;
                return;
            }

            bool extend = nested && State.ClipIds != null;
            if (extend && State.ClipDepth >= MaximumClipDepth) return;
            string id = "c" + (++_clipCount).ToString(CultureInfo.InvariantCulture);
            string definition = "<clipPath id=\"" + id + "\" clipPathUnits=\"userSpaceOnUse\"><path d=\"" + pathData + '"' +
                (evenOdd ? " clip-rule=\"evenodd\"" : string.Empty) + "/></clipPath>\n";
            Charge(definition.Length);
            _definitions.Append(definition);
            State.ClipIds = extend ? State.ClipIds + " " + id : id;
            State.ClipDepth = extend ? State.ClipDepth + 1 : 1;
            State.ClipRectangle = nested ? null : rectangle;
        }

        internal string ToSvg(double viewLeft, double viewTop, double viewWidth, double viewHeight, double widthPoints, double heightPoints) {
            var svg = new StringBuilder(_body.Length + _definitions.Length + 256);
            svg.Append("<svg xmlns=\"http://www.w3.org/2000/svg\" width=\"").Append(Number(widthPoints)).Append("pt\" height=\"")
                .Append(Number(heightPoints)).Append("pt\" viewBox=\"").Append(Number(viewLeft)).Append(' ').Append(Number(viewTop))
                .Append(' ').Append(Number(viewWidth)).Append(' ').Append(Number(viewHeight))
                .Append("\" preserveAspectRatio=\"none\" overflow=\"hidden\">\n");
            if (_definitions.Length > 0) svg.Append("<defs>\n").Append(_definitions).Append("</defs>\n");
            svg.Append(_body).Append("</svg>");
            return svg.ToString();
        }
    }

    private static string Number(double value) {
        if (double.IsNaN(value) || double.IsInfinity(value)) return "0";
        return OfficeRounding.Round(value, 3).ToString("0.###", CultureInfo.InvariantCulture);
    }

    // Unit direction components keep more digits than coordinates: they are multiplied by the full edge length.
    private static string Direction(double value) {
        if (double.IsNaN(value) || double.IsInfinity(value)) return "0";
        return OfficeRounding.Round(value, 6).ToString("0.######", CultureInfo.InvariantCulture);
    }

    private static string Color(int colorRef) =>
        "#" + (colorRef & 0xFF).ToString("x2", CultureInfo.InvariantCulture) +
        (colorRef >> 8 & 0xFF).ToString("x2", CultureInfo.InvariantCulture) +
        (colorRef >> 16 & 0xFF).ToString("x2", CultureInfo.InvariantCulture);

    private static string RectanglePath(double left, double top, double right, double bottom) =>
        "M" + Number(left) + " " + Number(top) + "H" + Number(right) + "V" + Number(bottom) + "H" + Number(left) + "Z";

    private static string MappedRectanglePath(SvgCanvas canvas, double left, double top, double right, double bottom) {
        (double x1, double y1) = canvas.Map(left, top);
        (double x2, double y2) = canvas.Map(right, top);
        (double x3, double y3) = canvas.Map(right, bottom);
        (double x4, double y4) = canvas.Map(left, bottom);
        return "M" + Number(x1) + " " + Number(y1) + "L" + Number(x2) + " " + Number(y2) + "L" + Number(x3) + " " + Number(y3) +
            "L" + Number(x4) + " " + Number(y4) + "Z";
    }

    private static (double Left, double Top, double Right, double Bottom)? MappedAxisRectangle(SvgCanvas canvas,
        double left, double top, double right, double bottom) {
        (double x1, double y1) = canvas.Map(left, top);
        (double x2, double y2) = canvas.Map(right, bottom);
        (double x3, double y3) = canvas.Map(right, top);
        (double x4, double y4) = canvas.Map(left, bottom);
        // Both edges must follow the axes: a shear keeps one edge aligned and turns the rectangle into a parallelogram.
        bool axisAligned = Math.Abs(y3 - y1) < 1e-6 && Math.Abs(x4 - x1) < 1e-6 ||
            Math.Abs(x3 - x1) < 1e-6 && Math.Abs(y4 - y1) < 1e-6;
        if (!axisAligned) return null;
        return (Math.Min(x1, x2), Math.Min(y1, y2), Math.Max(x1, x2), Math.Max(y1, y2));
    }

    private static string EllipsePath(SvgCanvas canvas, double left, double top, double right, double bottom) {
        const double Kappa = 0.5522847498D;
        double cx = (left + right) / 2D, cy = (top + bottom) / 2D, rx = (right - left) / 2D, ry = (bottom - top) / 2D;
        var points = new (double X, double Y)[] {
            (cx + rx, cy), (cx + rx, cy + ry * Kappa), (cx + rx * Kappa, cy + ry), (cx, cy + ry),
            (cx - rx * Kappa, cy + ry), (cx - rx, cy + ry * Kappa), (cx - rx, cy),
            (cx - rx, cy - ry * Kappa), (cx - rx * Kappa, cy - ry), (cx, cy - ry),
            (cx + rx * Kappa, cy - ry), (cx + rx, cy - ry * Kappa), (cx + rx, cy)
        };
        var path = new StringBuilder();
        (double sx, double sy) = canvas.Map(points[0].X, points[0].Y);
        path.Append('M').Append(Number(sx)).Append(' ').Append(Number(sy));
        for (int index = 1; index + 2 < points.Length; index += 3) {
            path.Append('C');
            for (int offset = 0; offset < 3; offset++) {
                (double x, double y) = canvas.Map(points[index + offset].X, points[index + offset].Y);
                if (offset > 0) path.Append(' ');
                path.Append(Number(x)).Append(' ').Append(Number(y));
            }
        }
        return path.Append('Z').ToString();
    }

    private static string RoundRectanglePath(SvgCanvas canvas, double left, double top, double right, double bottom,
        double cornerWidth, double cornerHeight) {
        const double Kappa = 0.5522847498D;
        if (left > right) (left, right) = (right, left);
        if (top > bottom) (top, bottom) = (bottom, top);
        double rx = Math.Min(Math.Abs(cornerWidth) / 2D, (right - left) / 2D);
        double ry = Math.Min(Math.Abs(cornerHeight) / 2D, (bottom - top) / 2D);
        if (rx <= 0 || ry <= 0) return MappedRectanglePath(canvas, left, top, right, bottom);
        var path = new StringBuilder();
        void Move(double x, double y) { (double mx, double my) = canvas.Map(x, y); path.Append('M').Append(Number(mx)).Append(' ').Append(Number(my)); }
        void Line(double x, double y) { (double mx, double my) = canvas.Map(x, y); path.Append('L').Append(Number(mx)).Append(' ').Append(Number(my)); }
        void Curve(double x1, double y1, double x2, double y2, double x3, double y3) {
            (double a, double b) = canvas.Map(x1, y1);
            (double c, double d) = canvas.Map(x2, y2);
            (double e, double f) = canvas.Map(x3, y3);
            path.Append('C').Append(Number(a)).Append(' ').Append(Number(b)).Append(' ').Append(Number(c)).Append(' ')
                .Append(Number(d)).Append(' ').Append(Number(e)).Append(' ').Append(Number(f));
        }
        Move(left + rx, top);
        Line(right - rx, top);
        Curve(right - rx + rx * Kappa, top, right, top + ry - ry * Kappa, right, top + ry);
        Line(right, bottom - ry);
        Curve(right, bottom - ry + ry * Kappa, right - rx + rx * Kappa, bottom, right - rx, bottom);
        Line(left + rx, bottom);
        Curve(left + rx - rx * Kappa, bottom, left, bottom - ry + ry * Kappa, left, bottom - ry);
        Line(left, top + ry);
        Curve(left, top + ry - ry * Kappa, left + rx - rx * Kappa, top, left + rx, top);
        return path.Append('Z').ToString();
    }

    private static string PolyPath(SvgCanvas canvas, IReadOnlyList<(double X, double Y)> points, bool close, string? startCommand = "M") {
        var path = new StringBuilder();
        for (int index = 0; index < points.Count; index++) {
            (double x, double y) = canvas.Map(points[index].X, points[index].Y);
            path.Append(index == 0 ? startCommand : "L").Append(Number(x)).Append(' ').Append(Number(y));
        }
        if (close && points.Count > 0) path.Append('Z');
        return path.ToString();
    }

    private static string BezierPath(SvgCanvas canvas, IReadOnlyList<(double X, double Y)> points, int start) {
        var path = new StringBuilder();
        for (int index = start; index + 2 < points.Count; index += 3) {
            path.Append('C');
            for (int offset = 0; offset < 3; offset++) {
                (double x, double y) = canvas.Map(points[index + offset].X, points[index + offset].Y);
                if (offset > 0) path.Append(' ');
                path.Append(Number(x)).Append(' ').Append(Number(y));
            }
        }
        return path.ToString();
    }

    private static string FillAttributes(SvgCanvas canvas, bool fill) {
        DeviceContext state = canvas.State;
        string fillValue = !fill || state.Brush.IsNull ? "none" : Color(state.Brush.Color);
        string rule = state.PolyFillMode == 2 ? "nonzero" : "evenodd";
        return " fill=\"" + fillValue + "\" fill-rule=\"" + rule + "\"";
    }

    private static string StrokeAttributes(SvgCanvas canvas, bool stroke) {
        MetafilePen pen = canvas.State.Pen;
        if (!stroke || pen.IsNull) return " stroke=\"none\"";
        double width = pen.Cosmetic || pen.Width <= 0 ? 1D : Math.Max(1D, pen.Width * canvas.LengthScale);
        var attributes = new StringBuilder();
        attributes.Append(" stroke=\"").Append(Color(pen.Color)).Append("\" stroke-width=\"").Append(Number(width)).Append('"');
        int cap = pen.Style & 0xF00;
        int join = pen.Style & 0xF000;
        attributes.Append(" stroke-linecap=\"").Append(cap == 0x100 ? "square" : cap == 0x200 ? "butt" : "round").Append('"');
        attributes.Append(" stroke-linejoin=\"").Append(join == 0x1000 ? "bevel" : join == 0x2000 ? "miter" : "round").Append('"');
        double unit = pen.Cosmetic ? 1D : width;
        string? dashes = (pen.Style & 0xF) switch {
            1 => Number(3 * unit) + " " + Number(unit),
            2 => Number(unit) + " " + Number(unit),
            3 => Number(3 * unit) + " " + Number(unit) + " " + Number(unit) + " " + Number(unit),
            4 => Number(3 * unit) + " " + Number(unit) + " " + Number(unit) + " " + Number(unit) + " " + Number(unit) + " " + Number(unit),
            _ => null
        };
        if (dashes != null) attributes.Append(" stroke-dasharray=\"").Append(dashes).Append('"');
        return attributes.ToString();
    }

    private static void DrawPath(SvgCanvas canvas, string data, bool fill, bool stroke) {
        if (string.IsNullOrEmpty(data)) return;
        if (canvas.Path != null) {
            canvas.AppendPathData(data);
            return;
        }

        if (canvas.State.ForegroundMix == 11) return;
        bool fills = fill && !canvas.State.Brush.IsNull;
        bool strokes = stroke && !canvas.State.Pen.IsNull;
        if (!fills && !strokes) return;
        canvas.AddElement("<path d=\"" + data + "\"" + FillAttributes(canvas, fill) + StrokeAttributes(canvas, stroke) + "/>");
    }

    private static void FillRectangle(SvgCanvas canvas, string pathData, int color) =>
        canvas.AddElement("<path d=\"" + pathData + "\" fill=\"" + Color(color) + "\" stroke=\"none\"/>");

    /// <summary>Draws text restricted to a logical rectangle (ETO_CLIPPED) for this one record.</summary>
    private static void DrawClippedText(SvgCanvas canvas, double x, double y, string text, IReadOnlyList<double>? advances,
        IReadOnlyList<double>? verticalAdvances, (double Left, double Top, double Right, double Bottom)? clip) {
        if (clip is not { } rectangle) {
            DrawText(canvas, x, y, text, advances, verticalAdvances);
            return;
        }

        DeviceContext state = canvas.State;
        string? clipIds = state.ClipIds;
        int clipDepth = state.ClipDepth;
        (double Left, double Top, double Right, double Bottom)? clipRectangle = state.ClipRectangle;
        canvas.IntersectClip(MappedRectanglePath(canvas, rectangle.Left, rectangle.Top, rectangle.Right, rectangle.Bottom),
            MappedAxisRectangle(canvas, rectangle.Left, rectangle.Top, rectangle.Right, rectangle.Bottom));
        DrawText(canvas, x, y, text, advances, verticalAdvances);
        state.ClipIds = clipIds;
        state.ClipDepth = clipDepth;
        state.ClipRectangle = clipRectangle;
    }

    /// <summary>The logical advance of text drawn without explicit advances, from the font's average character width.</summary>
    private static double EstimateTextAdvance(MetafileFont font, int length) {
        double width = Math.Abs(font.Width);
        if (width <= 0) {
            double height = Math.Abs(font.Height);
            double em = font.Height < 0 ? height : height > 0 ? height / 1.15D : 12D;
            width = em * 0.5D;
        }
        return width * length;
    }

    /// <summary>Draws text at a logical reference point with the selected font and alignment.</summary>
    private static void DrawText(SvgCanvas canvas, double x, double y, string text, IReadOnlyList<double>? advances,
        IReadOnlyList<double>? verticalAdvances = null) {
        DeviceContext state = canvas.State;
        text = CleanText(text);
        if (text.Length == 0) return;
        // Blank text draws no glyphs but still paints its background and moves the current position.
        bool blank = text.Trim().Length == 0;
        bool updatePosition = (state.TextAlign & 1) != 0;
        if (updatePosition) (x, y) = state.Position;
        MetafileFont font = state.Font;
        (double ox, double oy) = canvas.Map(x, y);
        (double ux, double uy) = canvas.Map(x + 1, y);
        (double vx, double vy) = canvas.Map(x, y + 1);
        double baselineScale = Math.Sqrt((ux - ox) * (ux - ox) + (uy - oy) * (uy - oy));
        double verticalScale = Math.Sqrt((vx - ox) * (vx - ox) + (vy - oy) * (vy - oy));
        if (baselineScale <= 0) baselineScale = 1;
        if (verticalScale <= 0) verticalScale = 1;
        double angle = Math.Atan2(uy - oy, ux - ox) * 180D / Math.PI;
        if (ux - ox < 0) angle = Math.Atan2(-(uy - oy), -(ux - ox)) * 180D / Math.PI;
        // The device length of one logical unit down the text's own vertical axis, signed by the mapping.
        double baselineRadians = angle * Math.PI / 180D;
        double signedVerticalScale = -(vx - ox) * Math.Sin(baselineRadians) + (vy - oy) * Math.Cos(baselineRadians);
        angle -= font.Escapement / 10D;
        double height = Math.Abs(font.Height);
        double size = font.Height < 0 ? height : height > 0 ? height / 1.15D : 12D;
        size *= verticalScale;
        if (size <= 0) return;

        double total = 0;
        if (advances != null) foreach (double advance in advances) total += advance;
        total *= baselineScale;
        int horizontal = state.TextAlign & 6;
        int vertical = state.TextAlign & 24;
        double start = ox;
        string anchor = "start";
        if (advances != null && total > 0) {
            if (horizontal == 6) start = ox - total / 2D;
            else if (horizontal == 2) start = ox - total;
        } else if (horizontal == 6) {
            anchor = "middle";
        } else if (horizontal == 2) {
            anchor = "end";
        }

        double baseline = oy;
        if (vertical == 0) baseline = oy + size * 0.905D;
        else if (vertical == 8) baseline = oy - size * 0.212D;

        // An explicit advance array is used as written, a zero sum included; only an absent array or a negative
        // sum falls back to the estimate.
        bool explicitAdvance = advances != null && total >= 0;
        double logicalAdvance = explicitAdvance ? Sum(advances!) : EstimateTextAdvance(font, text.Length);
        double width = explicitAdvance ? total : logicalAdvance * baselineScale;
        double left = anchor == "middle" ? start - width / 2D : anchor == "end" ? start - width : start;
        string rotation = Math.Abs(angle) > 0.01D
            ? " transform=\"rotate(" + Number(angle) + " " + Number(ox) + " " + Number(oy) + ")\""
            : string.Empty;
        // An opaque background mode paints the character cells in the background colour before the glyphs.
        if (state.BackgroundMode == 2) AddBar(baseline - size * 0.905D, size * 1.117D, state.BackgroundColor);

        bool staggered = verticalAdvances != null && verticalAdvances.Count == text.Length && verticalAdvances.Any(advance => advance != 0);
        var element = new StringBuilder();
        element.Append("<text x=\"");
        if (advances != null && total > 0 && text.Length == advances.Count) {
            double position = start;
            for (int index = 0; index < text.Length; index++) {
                if (index > 0) element.Append(' ');
                element.Append(Number(position));
                position += advances[index] * baselineScale;
            }
        } else {
            element.Append(Number(start));
        }
        element.Append("\" y=\"");
        if (staggered) {
            double offset = 0;
            for (int index = 0; index < text.Length; index++) {
                if (index > 0) element.Append(' ');
                element.Append(Number(baseline + offset * signedVerticalScale));
                offset += verticalAdvances![index];
            }
        } else {
            element.Append(Number(baseline));
        }
        element.Append('"').Append(rotation);
        element.Append(" font-family=\"").Append(EscapeXml(font.FaceName.Length == 0 ? "Arial" : font.FaceName)).Append('"');
        element.Append(" font-size=\"").Append(Number(size)).Append('"');
        if (font.Weight >= 600) element.Append(" font-weight=\"bold\"");
        if (font.Italic) element.Append(" font-style=\"italic\"");
        if (anchor != "start") element.Append(" text-anchor=\"").Append(anchor).Append('"');
        element.Append(" fill=\"").Append(Color(state.TextColor)).Append("\" xml:space=\"preserve\">").Append(EscapeXml(text)).Append("</text>");
        if (!blank) canvas.AddElement(element.ToString());

        // Decorations are drawn as filled bars: the SVG drawing reader does not paint text-decoration.
        double thickness = Math.Max(size * 0.05D, 0.5D);
        if (font.Underline) AddBar(baseline + size * 0.1D, thickness, state.TextColor);
        if (font.StrikeOut) AddBar(baseline - size * 0.28D, thickness, state.TextColor);

        if (updatePosition) state.Position = (x + logicalAdvance, y + (staggered ? Sum(verticalAdvances!) : 0));

        void AddBar(double top, double height, int color) => canvas.AddElement("<rect x=\"" + Number(left) + "\" y=\"" + Number(top) +
            "\" width=\"" + Number(width) + "\" height=\"" + Number(height) + "\"" + rotation + " fill=\"" + Color(color) + "\"/>");
    }

    private static double Sum(IReadOnlyList<double> values) {
        double total = 0;
        foreach (double value in values) total += value;
        return total;
    }

    private static string CleanText(string text) {
        var clean = new StringBuilder(text.Length);
        foreach (char character in text) {
            if (character == '\t') clean.Append(' ');
            else if (character >= 0x20 && character != 0xFFFE && character != 0xFFFF && !char.IsSurrogate(character)) clean.Append(character);
            else if (char.IsSurrogate(character)) clean.Append(character);
            else clean.Append(' ');
        }
        return clean.ToString();
    }

    private static string EscapeXml(string text) =>
        text.Replace("&", "&amp;").Replace("<", "&lt;").Replace(">", "&gt;").Replace("\"", "&quot;");

    /// <summary>Draws a device-independent bitmap into a logical destination rectangle.</summary>
    private static void DrawBitmap(SvgCanvas canvas, byte[] data, int infoOffset, int infoSize, int bitsOffset, int bitsSize,
        double destinationX, double destinationY, double destinationWidth, double destinationHeight,
        int sourceX, int sourceY, int sourceWidth, int sourceHeight) {
        if (infoSize < 12 || bitsSize <= 0 || infoOffset < 0 || bitsOffset < 0 ||
            infoOffset > data.Length - infoSize || bitsOffset > data.Length - bitsSize) return;
        int headerSize = ReadInt32(data, infoOffset);
        if (headerSize < 12 || headerSize > infoSize) return;
        int bitmapWidth, bitmapHeight, compression = 0;
        if (headerSize == 12) {
            bitmapWidth = ReadUInt16(data, infoOffset + 4);
            bitmapHeight = ReadInt16(data, infoOffset + 6);
        } else {
            bitmapWidth = ReadInt32(data, infoOffset + 4);
            bitmapHeight = ReadInt32(data, infoOffset + 8);
            compression = ReadInt32(data, infoOffset + 16);
        }
        // A negative height marks a top-down bitmap; int.MinValue has no positive counterpart.
        if (bitmapHeight == int.MinValue) return;
        bitmapHeight = Math.Abs(bitmapHeight);
        if (bitmapWidth <= 0 || bitmapHeight <= 0) return;

        string mediaType;
        byte[] image;
        if (!canvas.TryChargeBitmap(0, bitsSize)) return;
        if (compression is 4 or 5) {
            image = new byte[bitsSize];
            Buffer.BlockCopy(data, bitsOffset, image, 0, bitsSize);
            // The SVG reader rejects the whole picture for an unreadable embedded image, so only a readable one is kept.
            OfficeImageFormat expected = compression == 4 ? OfficeImageFormat.Jpeg : OfficeImageFormat.Png;
            if (!OfficeImageReader.TryIdentifyByContent(image, null, out OfficeImageInfo? info) || info == null || info.Format != expected ||
                !OfficeRasterGuards.TryEnsurePixelCount(info.Width, info.Height, out _) ||
                !canvas.TryChargeBitmap((long)info.Width * info.Height, 0)) return;
            // Valid chunks or markers can still carry pixel data that ends early, which later image preparation rejects.
            try {
                OfficeRasterImage? pixels;
                bool decodable = compression == 4 ? OfficeJpegCodec.TryDecode(image, out pixels) : OfficePngReader.TryDecode(image, out pixels);
                if (!decodable || pixels == null) return;
            } catch (Exception exception) when (exception is NotSupportedException or InvalidOperationException or InvalidDataException) {
                return;
            }
            mediaType = compression == 4 ? "image/jpeg" : "image/png";
        } else {
            // The BMP reader refuses a larger bitmap from its header, so that costs nothing.
            if (OfficeRasterGuards.TryEnsurePixelCount(bitmapWidth, bitmapHeight, out int bitmapPixels) &&
                !canvas.TryChargeBitmap(bitmapPixels, infoSize)) return;
            var bitmap = new byte[14 + infoSize + bitsSize];
            bitmap[0] = (byte)'B';
            bitmap[1] = (byte)'M';
            WriteInt32(bitmap, 2, bitmap.Length);
            WriteInt32(bitmap, 10, 14 + infoSize);
            Buffer.BlockCopy(data, infoOffset, bitmap, 14, infoSize);
            Buffer.BlockCopy(data, bitsOffset, bitmap, 14 + infoSize, bitsSize);
            // The bitmap is decoded here and carried as PNG, so a variant the drawing pipeline cannot read is left out
            // of the picture instead of failing the whole document.
            if (!OfficeBmpReader.TryDecode(bitmap, out OfficeRasterImage? decoded) || decoded == null) return;
            mediaType = "image/png";
            image = OfficePngWriter.Encode(decoded);
        }

        string href = "data:" + mediaType + ";base64," + Convert.ToBase64String(image);
        bool wholeImage = sourceWidth <= 0 || sourceHeight <= 0 ||
            sourceX == 0 && sourceY == 0 && sourceWidth == bitmapWidth && sourceHeight == bitmapHeight;
        (double x0, double y0) = canvas.Map(destinationX, destinationY);
        (double xu, double yu) = canvas.Map(destinationX + destinationWidth, destinationY);
        (double xv, double yv) = canvas.Map(destinationX, destinationY + destinationHeight);
        if (Math.Abs(yu - y0) > 1e-6 || Math.Abs(xv - x0) > 1e-6) {
            // A rotated destination (a quarter turn or any other angle) maps the unit square through the full transform,
            // so the bitmap keeps its orientation instead of being mirrored into the rotated box.
            double determinant = (xu - x0) * (yv - y0) - (yu - y0) * (xv - x0);
            if (Math.Abs(determinant) < 1e-12) return;
            // The image carries the device size of each edge, so the matrix holds only unit-length edge directions:
            // the SVG reader bounds transform coefficients, which a scaled unit square would exceed.
            double edgeWidth = Math.Sqrt((xu - x0) * (xu - x0) + (yu - y0) * (yu - y0));
            double edgeHeight = Math.Sqrt((xv - x0) * (xv - x0) + (yv - y0) * (yv - y0));
            string matrix = " transform=\"matrix(" + Direction((xu - x0) / edgeWidth) + " " + Direction((yu - y0) / edgeWidth) + " " +
                Direction((xv - x0) / edgeHeight) + " " + Direction((yv - y0) / edgeHeight) + " " + Number(x0) + " " + Number(y0) + ")\"";
            canvas.AddElement(BitmapElement(0, 0, edgeWidth, edgeHeight, matrix));
            return;
        }

        (double Left, double Top, double Right, double Bottom)? target = MappedAxisRectangle(canvas,
            destinationX, destinationY, destinationX + destinationWidth, destinationY + destinationHeight);
        if (target is not { } box || box.Right - box.Left <= 0 || box.Bottom - box.Top <= 0) return;
        (double x1, double y1) = canvas.Map(destinationX + destinationWidth, destinationY + destinationHeight);
        bool flipX = x1 < x0, flipY = y1 < y0;
        string transform = flipX || flipY
            ? " transform=\"translate(" + Number(flipX ? box.Left + box.Right : 0) + " " + Number(flipY ? box.Top + box.Bottom : 0) +
              ") scale(" + (flipX ? "-1" : "1") + " " + (flipY ? "-1" : "1") + ")\""
            : string.Empty;
        canvas.AddElement(BitmapElement(box.Left, box.Top, box.Right - box.Left, box.Bottom - box.Top, transform));

        string BitmapElement(double left, double top, double width, double height, string elementTransform) {
            if (wholeImage) {
                return "<image x=\"" + Number(left) + "\" y=\"" + Number(top) + "\" width=\"" + Number(width) + "\" height=\"" + Number(height) +
                    "\" preserveAspectRatio=\"none\"" + elementTransform + " href=\"" + href + "\"/>";
            }

            return "<svg x=\"" + Number(left) + "\" y=\"" + Number(top) + "\" width=\"" + Number(width) + "\" height=\"" + Number(height) +
                "\" viewBox=\"" + sourceX.ToString(CultureInfo.InvariantCulture) + " " + sourceY.ToString(CultureInfo.InvariantCulture) + " " +
                sourceWidth.ToString(CultureInfo.InvariantCulture) + " " + sourceHeight.ToString(CultureInfo.InvariantCulture) +
                "\" preserveAspectRatio=\"none\"" + elementTransform + "><image width=\"" + bitmapWidth.ToString(CultureInfo.InvariantCulture) +
                "\" height=\"" + bitmapHeight.ToString(CultureInfo.InvariantCulture) + "\" preserveAspectRatio=\"none\" href=\"" + href + "\"/></svg>";
        }
    }

    private static void WriteInt32(byte[] target, int offset, int value) {
        target[offset] = (byte)value;
        target[offset + 1] = (byte)(value >> 8);
        target[offset + 2] = (byte)(value >> 16);
        target[offset + 3] = (byte)(value >> 24);
    }

    /// <summary>Decodes single-byte text for a GDI character set.</summary>
    private static string DecodeAnsi(byte[] data, int offset, int length, int charset) {
        if (charset == 2) {
            // Symbol fonts address their glyphs through the private-use range.
            var symbols = new StringBuilder(length);
            for (int index = 0; index < length; index++) symbols.Append((char)(0xF000 + data[offset + index]));
            return symbols.ToString();
        }
        return OfficeLegacySingleByteEncoding.Decode(data, offset, length, CodePageForCharset(charset));
    }

    // The single-byte code page of a GDI character set. Double-byte sets are read as Windows-1252.
    private static int CodePageForCharset(int charset) => charset switch {
        77 => 10000,
        161 => 1253,
        162 => 1254,
        163 => 1258,
        177 => 1255,
        178 => 1256,
        186 => 1257,
        204 => 1251,
        222 => 874,
        238 => 1250,
        255 => 437,
        _ => 1252
    };

    private static MetafileBrush StockBrush(int index) => index switch {
        0 => new MetafileBrush { Color = 0xFFFFFF },
        1 => new MetafileBrush { Color = 0xC0C0C0 },
        2 => new MetafileBrush { Color = 0x808080 },
        3 => new MetafileBrush { Color = 0x404040 },
        4 => new MetafileBrush { Color = 0 },
        _ => new MetafileBrush { IsNull = true }
    };
}
