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
/// paths, shapes, text, clipping, pattern fills and device-independent bitmaps with the raster operations that mask them.
/// EMF+ records are drawn when all of them are supported or when the file has no EMF records to fall back to. Records
/// that do not change the picture (palettes, colour management, comments) are skipped. A metafile without drawing
/// records, or one the converter cannot read, is not converted.
/// </remarks>
internal static partial class OfficeMetafileSvgConverter {
    private const int MaximumRecordCount = 2_000_000;
    private const int MaximumSvgCharacters = 64 * 1024 * 1024;
    // All work of one picture that its size does not show, in pixels. A few kilobytes can declare a bitmap of the largest
    // accepted size, and every record can repeat that bitmap or a long path.
    private const long MaximumWork = 8 * OfficeRasterGuards.MaxPixels;
    // Mapping and writing one point takes about as long as decoding this many pixels.
    private const int PointWork = 100;
    // A saved state counts for the memory it holds until it is restored.
    private const int SavedStateWork = 2048;
    // The SVG drawing reader rejects a document whose elements nest deeper than 64 levels below the root.
    private const int SvgReaderNestingDepth = 64;
    // The deepest element markup nests one level: a cropped bitmap is an inner svg around its image.
    private const int ElementNestingDepth = 1;
    // The definitions of a picture: defs, pattern, group and shape.
    private const int DefinitionNestingDepth = 4;
    // Deeper intersections keep the current clip, so each element carries a bounded number of clip groups and the
    // deepest element still fits under the reader's nesting limit.
    private const int MaximumClipDepth = SvgReaderNestingDepth - ElementNestingDepth;
    // Fills with a tiled pattern each need their own layer when drawn; later ones take the average colour.
    private const int MaximumPatternFills = 256;
    // A larger page is written in smaller units: the SVG reader counts the surfaces of patterns and images in them. Only the
    // numbers change; the picture stays a vector drawing of the same physical size.
    private const double MaximumViewDimension = 1000D;
    private const double MaximumPatternSurface = 32_000_000D;
    // The largest size in points a picture asks for; hosts place it into their own frame anyway.
    private const double MaximumPagePoints = 2880D;
    // Pictures inside pictures: an EMF+ image object can hold another metafile.
    private const int MaximumPictureDepth = 5;
    // The root element, its attributes and the definitions wrapper written around the collected output.
    private const int SvgFrameCharacters = 512;

    /// <summary>Converts EMF or WMF bytes to UTF-8 SVG bytes.</summary>
    /// <returns><c>true</c> when the data is a metafile that drew at least one element.</returns>
    internal static bool TryConvert(byte[]? data, out byte[] svg, CancellationToken cancellationToken = default) =>
        TryConvert(data, 0, out svg, out _, cancellationToken);

    /// <summary>Converts EMF or WMF bytes to UTF-8 SVG bytes and reports whether every drawing record was drawn.</summary>
    /// <param name="data">The metafile bytes.</param>
    /// <param name="svg">The SVG bytes, or an empty array when the metafile is not converted.</param>
    /// <param name="complete"><c>false</c> when the metafile holds drawing records the converter does not draw (flood fills,
    /// inverted regions and similar), so the SVG shows only part of the picture.</param>
    /// <param name="cancellationToken">Cancels a long conversion.</param>
    /// <returns><c>true</c> when the data is a metafile that drew at least one element.</returns>
    internal static bool TryConvert(byte[]? data, out byte[] svg, out bool complete, CancellationToken cancellationToken = default) {
        bool converted = TryConvert(data, 0, out svg, out string? omitted, cancellationToken);
        complete = converted && omitted == null;
        return converted;
    }

    /// <summary>Converts EMF or WMF bytes and names the drawing records that were left out.</summary>
    /// <param name="data">The metafile bytes.</param>
    /// <param name="svg">The SVG bytes, or an empty array when the metafile is not converted.</param>
    /// <param name="omitted">The record names that are not drawn, or <c>null</c> when the picture is complete.</param>
    /// <param name="cancellationToken">Cancels a long conversion.</param>
    internal static bool TryConvert(byte[]? data, out byte[] svg, out string? omitted, CancellationToken cancellationToken) =>
        TryConvert(data, 0, out svg, out omitted, cancellationToken);

    private static bool TryConvert(byte[]? data, int depth, out byte[] svg, out string? omitted, CancellationToken cancellationToken) {
        svg = Array.Empty<byte>();
        omitted = null;
        if (data == null) return false;
        bool emf = IsEmf(data);
        if (!emf && !IsWmf(data)) return false;
        string? text;
        try {
            text = emf ? ConvertEmf(data, depth, null, out omitted, out _, cancellationToken) : ConvertWmf(data, depth, null, out omitted, out _, cancellationToken);
        } catch (Exception exception) when (exception is InvalidDataException or OverflowException or ArgumentException or IndexOutOfRangeException) {
            // A malformed record leaves the picture unconverted instead of failing the document.
            return false;
        }

        if (text == null) return false;
        svg = Encoding.UTF8.GetBytes(text);
        return true;
    }

    /// <summary>Whether the bytes start with an EMF or WMF header.</summary>
    internal static bool IsMetafile(byte[]? data) => data != null && (IsEmf(data) || IsWmf(data));

    internal static OfficeImageFormat GetFormat(byte[] data) =>
        IsEmf(data) ? OfficeImageFormat.Emf : IsWmf(data) ? OfficeImageFormat.Wmf : OfficeImageFormat.Unknown;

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
        /// <summary>User-style dash lengths: logical units for a geometric pen, device units for a cosmetic one.</summary>
        internal double[]? Dashes { get; set; }
        internal bool IsNull => (Style & 0xF) == 5;
    }

    private sealed class MetafileBrush {
        internal int Color { get; set; }
        internal bool IsNull { get; set; }
        /// <summary>The hatch style, or -1.</summary>
        internal int Hatch { get; set; } = -1;
        internal MetafilePattern? Pattern { get; set; }
        internal bool IsTiled => Hatch >= 0 || Pattern != null;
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
        internal double TextOpacity { get; set; } = 1D;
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
        internal int ArcDirection { get; set; } = 1;
        internal int ClipDepth { get; set; }
        internal (double Left, double Top, double Right, double Bottom)? ClipRectangle { get; set; }
        internal (double X, double Y) Position { get; set; }

        internal DeviceContext Clone() => (DeviceContext)MemberwiseClone();
    }

    private const string NestedPicture = "picture inside the picture";

    /// <summary>What an outer picture has to know of a converted one: its output units per device pixel and its element levels.</summary>
    private readonly record struct PictureSize(double Scale, int Nesting) {
        internal static PictureSize Default => new(1D, DefinitionNestingDepth);
    }

    /// <summary>What one playback of a picture may still do. The pictures inside it draw on the same budget.</summary>
    private sealed class WorkBudget {
        private long _work = MaximumWork;
        private long _characters = MaximumSvgCharacters - SvgFrameCharacters;
        private int _records = MaximumRecordCount;

        internal bool HasRoom => _characters >= 0;

        internal bool TrySpend(long work) {
            if (work > _work) return false;
            _work -= work;
            return true;
        }

        internal void Return(long work) => _work += work;

        /// <summary>Counts output before it is appended.</summary>
        internal void SpendCharacters(long characters) {
            _characters -= characters;
            if (_characters < 0) throw new InvalidDataException("The metafile is too large to convert.");
        }

        internal void CountRecord(CancellationToken cancellationToken) {
            if (--_records < 0) throw new InvalidDataException("The metafile has too many records.");
            if ((_records & 1023) == 0) cancellationToken.ThrowIfCancellationRequested();
        }
    }

    /// <summary>Collects SVG output for one metafile in device coordinates.</summary>
    private sealed class SvgCanvas {
        private readonly StringBuilder _definitions = new();
        private readonly StringBuilder _body = new();
        private readonly Stack<DeviceContext> _saved = new();
        private int _elementCount;
        // Definitions written before, by their content: many files set the same clip for every element.
        private readonly Dictionary<string, string> _shared = new(StringComparer.Ordinal);

        private readonly SortedSet<string> _omitted = new(StringComparer.Ordinal);
        // Lines drawn one after another with the same pen, kept as one path: charts and maps draw every segment in its own record.
        private StringBuilder? _strokePath;
        private string _strokeAttributes = string.Empty, _strokeEnd = string.Empty;
        private string? _strokeClipIds;
        private int _strokeClipDepth;
        private int _paintCount;

        internal SvgCanvas(double pixelsPerMillimeterX, double pixelsPerMillimeterY,
            double viewLeft = 0, double viewTop = 0, double viewWidth = 0, double viewHeight = 0, double hairline = 1) {
            double largest = Math.Max(viewWidth, viewHeight);
            OutputScale = largest > MaximumViewDimension ? MaximumViewDimension / largest : 1D;
            ViewLeft = viewLeft * OutputScale;
            ViewTop = viewTop * OutputScale;
            ViewWidth = viewWidth * OutputScale;
            ViewHeight = viewHeight * OutputScale;
            Hairline = hairline * OutputScale;
            PixelsPerMillimeterX = pixelsPerMillimeterX > 0 ? pixelsPerMillimeterX : 96D / 25.4D;
            PixelsPerMillimeterY = pixelsPerMillimeterY > 0 ? pixelsPerMillimeterY : 96D / 25.4D;
        }

        /// <summary>Output units for one device unit; below one for a page larger than the SVG reader accepts.</summary>
        internal double OutputScale { get; }
        internal double ViewLeft { get; }
        internal double ViewTop { get; }
        internal double ViewWidth { get; }
        internal double ViewHeight { get; }
        /// <summary>The width of the thinnest line, in output units.</summary>
        internal double Hairline { get; }
        internal int Depth { get; set; }
        internal CancellationToken CancellationToken { get; set; }
        internal WorkBudget Budget { get; set; } = new();
        internal DeviceContext State { get; set; } = new();
        /// <summary>Plays records for their state only: the EMF records of a picture that is drawn from its EMF+ records.</summary>
        internal bool Muted { get; set; }
        /// <summary>The brush of an open PATINVERT pair, when the current shape lies in its area and shows through in this brush.</summary>
        internal MetafileBrush? InvertBrush { get; private set; }
        private Inversion? _inversion;
        /// <summary>The levels of elements below the root.</summary>
        internal int Nesting { get; private set; }
        internal PendingBitmap? Pending { get; set; }
        internal int PatternFills { get; set; }
        internal double PixelsPerMillimeterX { get; }
        internal double PixelsPerMillimeterY { get; }
        internal Dictionary<int, object> Objects { get; } = new();
        internal StringBuilder? Path { get; private set; }
        internal bool HasContent => _elementCount > 0;
        /// <summary>How many shapes and images were written, to compare two copies of one picture.</summary>
        internal int ShapeCount { get; private set; }
        /// <summary>Whether the output is still within its size limit.</summary>
        internal bool HasRoom => Budget.HasRoom;

        /// <summary>The names of the drawing records that were skipped, or <c>null</c>.</summary>
        internal string? Omitted => _omitted.Count == 0 ? null : string.Join(", ", _omitted);

        internal void Omit(string record) {
            if (!Muted) _omitted.Add(record);
        }

        internal void Save() {
            ChargeSavedState();
            _saved.Push(State.Clone());
        }

        internal void ChargeSavedState() {
            if (!Budget.TrySpend(SavedStateWork)) throw new InvalidDataException("The metafile saves too many states.");
        }

        internal void ReleaseSavedStates(int count) => Budget.Return((long)count * SavedStateWork);

        internal void Restore(int relative) {
            if (_saved.Count == 0) return;
            int count = relative < 0 ? -relative : Math.Max(1, _saved.Count - relative + 1);
            DeviceContext? state = null;
            for (int index = 0; index < count && _saved.Count > 0; index++) {
                state = _saved.Pop();
                ReleaseSavedStates(1);
            }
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
            return (point.X * OutputScale, point.Y * OutputScale);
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

        /// <summary>The colour a shape shows between a pair of PATINVERT fills: drawing over the inverted area and inverting
        /// it again leaves the brush where black was drawn.</summary>
        internal int Paint(int color) => InvertBrush is { } brush ? brush.IsTiled ? AverageColor(this, brush) ^ color : brush.Color ^ color : color;

        private sealed record Inversion(MetafileBrush Brush, string Path, string? ClipIds, bool CurvedClip, (double Left, double Top, double Right, double Bottom) Area);

        /// <summary>Starts a PATINVERT pair, or ends it with the same brush over the same area.</summary>
        internal bool TryInvert(MetafileBrush brush, string path) {
            if (_inversion is not { } open) {
                _inversion = new Inversion(brush, path, State.ClipIds, State.ClipIds != null && State.ClipRectangle == null, Clipped(Bounds(path)));
                InvertBrush = brush;
                return true;
            }
            if (open.Path != path || open.ClipIds != State.ClipIds || !SameBrush(open.Brush, brush)) return false;
            _inversion = null;
            InvertBrush = null;
            return true;
        }

        /// <summary>Decides whether the next shape lies in the inverted area. One that is only partly inside cannot be drawn exactly.</summary>
        internal void PlaceShape(string path) {
            if (_inversion != null) PlaceShape(Bounds(path));
        }

        internal void PlaceShape((double Left, double Top, double Right, double Bottom) bounds) {
            if (_inversion is not { } open) return;
            bounds = Clipped(bounds);
            (double left, double top, double right, double bottom) = open.Area;
            double tolerance = 2D * Hairline;
            bool outside = bounds.Left >= right || bounds.Right <= left || bounds.Top >= bottom || bounds.Bottom <= top;
            InvertBrush = outside ? null : open.Brush;
            if (!outside && (open.CurvedClip && open.ClipIds != State.ClipIds || bounds.Left < left - tolerance || bounds.Right > right + tolerance ||
                bounds.Top < top - tolerance || bounds.Bottom > bottom + tolerance)) Omit("PATINVERT");
        }

        private (double Left, double Top, double Right, double Bottom) Clipped((double Left, double Top, double Right, double Bottom) bounds) =>
            State.ClipIds != null && State.ClipRectangle is { } clip
                ? (Math.Max(bounds.Left, clip.Left), Math.Max(bounds.Top, clip.Top), Math.Min(bounds.Right, clip.Right), Math.Min(bounds.Bottom, clip.Bottom))
                : bounds;

        /// <summary>The box around the points of path data written by this converter.</summary>
        private static (double Left, double Top, double Right, double Bottom) Bounds(string path) {
            double left = double.MaxValue, top = double.MaxValue, right = double.MinValue, bottom = double.MinValue;
            bool vertical = false;
            foreach (string part in path.Split(PathSeparators, StringSplitOptions.RemoveEmptyEntries)) {
                double value = double.Parse(part, CultureInfo.InvariantCulture);
                if (vertical) (top, bottom) = (Math.Min(top, value), Math.Max(bottom, value));
                else (left, right) = (Math.Min(left, value), Math.Max(right, value));
                vertical = !vertical;
            }
            return (left, top, right, bottom);
        }

        private static readonly char[] PathSeparators = { 'M', 'L', 'C', 'Z', ' ' };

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
        internal bool TryChargeBitmap(long pixels, long bytes) => TryCharge(pixels + bytes);

        /// <summary>Counts the points of a stored shape before its path is written.</summary>
        internal bool TryChargePoints(long points) => TryCharge(points * PointWork);

        private bool TryCharge(long work) {
            if (Budget.TrySpend(work)) return true;
            Omit("content past the size limit");
            return false;
        }

        /// <summary>Whether another fill with a tiled pattern still fits the surfaces the SVG reader allows.</summary>
        internal bool TryChargePattern() =>
            ++PatternFills <= MaximumPatternFills && PatternFills * 2D * ViewWidth * ViewHeight <= MaximumPatternSurface;

        internal string AddDefinition(Func<string, string> create) {
            string content = create(string.Empty);
            if (_shared.TryGetValue(content, out string? existing)) return existing;
            string id = "p" + (++_paintCount).ToString(CultureInfo.InvariantCulture);
            string definition = create(id);
            Budget.SpendCharacters(definition.Length);
            Nesting = Math.Max(Nesting, DefinitionNestingDepth);
            _definitions.Append(definition);
            // Only the short ones are kept for comparison; a long one is rarely repeated.
            if (content.Length <= 2048 && _shared.Count < 4096) _shared.Add(content, id);
            return id;
        }

        /// <summary>A prefix for the names of an inner picture's definitions.</summary>
        internal string NextPrefix() => "n" + (++_paintCount).ToString(CultureInfo.InvariantCulture) + "_";

        /// <summary>Adds a line, joined to the lines before it when they share pen and clip.</summary>
        internal void AddStroke(string data, string attributes, bool open) {
            if (Muted) return;
            FlushBitmap();
            // Only the lines that end where the next one starts are joined; anything else keeps its own subpath.
            if (_strokePath != null && (_strokeAttributes != attributes || _strokeClipIds != State.ClipIds || _strokePath.Length > 200_000)) FlushStroke();
            if (_strokePath == null) {
                _strokePath = new StringBuilder();
                _strokeAttributes = attributes;
                _strokeClipIds = State.ClipIds;
                _strokeClipDepth = State.ClipDepth;
                _strokeEnd = string.Empty;
            }
            Budget.SpendCharacters(data.Length);
            int first = data.IndexOf('L');
            bool single = open && first > 1 && data.IndexOf('M', 1) < 0;
            string start = single ? data.Substring(1, first - 1) : string.Empty;
            _strokePath.Append(single && start == _strokeEnd ? data.Substring(first) : data);
            _strokeEnd = single ? data.Substring(data.LastIndexOf('L') + 1) : string.Empty;
        }

        private void FlushStroke() {
            if (_strokePath == null) return;
            string element = "<path d=\"" + _strokePath + "\"" + _strokeAttributes + "/>";
            _strokePath = null;
            WriteElement(element, _strokeClipIds, _strokeClipDepth);
        }

        private void FlushBitmap() {
            if (Pending is not { } pending) return;
            Pending = null;
            pending.DrawAlone(this);
        }

        internal void Flush() {
            FlushBitmap();
            FlushStroke();
        }

        /// <summary>Starts the page again. A clip keeps what is outside it, so only an opaque colour can cover the rest.</summary>
        internal void Clear(bool opaque) {
            if (State.ClipIds == null) {
                Pending = null;
                _strokePath = null;
                _body.Clear();
                _elementCount = ShapeCount = 0;
            } else if (!opaque && (HasContent || Pending != null || _strokePath != null)) {
                Omit("Clear inside a clip");
            }
        }

        /// <summary>
        /// Whether an inner picture still fits under the current clip. The SVG reader refuses the whole document for one
        /// element that nests too deep. Everything else fits under the deepest clip.
        /// </summary>
        internal bool HasRoomFor(int nesting) {
            if ((State.ClipIds == null ? 0 : State.ClipDepth) + nesting <= SvgReaderNestingDepth) return true;
            Omit(NestedPicture);
            return false;
        }

        internal void AddElement(string element, int nesting = ElementNestingDepth) {
            if (Muted) return;
            Flush();
            WriteElement(element, State.ClipIds, State.ClipIds == null ? 0 : State.ClipDepth, nesting);
        }

        /// <summary>Adds an element under a clip that was set earlier.</summary>
        internal void AddElement(string element, string? clipIds, int clipDepth) {
            FlushStroke();
            WriteElement(element, clipIds, clipDepth);
        }

        /// <summary>Ends the picture: held-back elements are written and an unfinished inversion is reported.</summary>
        internal void Finish() {
            Flush();
            if (_inversion != null) Omit("PATINVERT");
        }

        private void WriteElement(string element, string? clipIds, int depth, int nesting = ElementNestingDepth) {
            Nesting = Math.Max(Nesting, depth + nesting);
            // Each clip adds '<g clip-path="url(#' + id + ')">' and '</g>'; the ids and their separators make up the id string.
            Budget.SpendCharacters(element.Length + 1L + (clipIds == null ? 0 : clipIds.Length - (depth - 1) + depth * 26L));
            string[] clips = clipIds?.Split(' ') ?? Array.Empty<string>();
            foreach (string clip in clips) _body.Append("<g clip-path=\"url(#").Append(clip).Append(")\">");
            _body.Append(element);
            for (int index = 0; index < clips.Length; index++) _body.Append("</g>");
            _body.Append('\n');
            if (!element.StartsWith("<text", StringComparison.Ordinal)) ShapeCount++;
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
            string id = AddDefinition(name => "<clipPath id=\"" + name + "\" clipPathUnits=\"userSpaceOnUse\"><path d=\"" + pathData + '"' +
                (evenOdd ? " clip-rule=\"evenodd\"" : string.Empty) + "/></clipPath>\n");
            // The same clip again changes nothing.
            if (extend && State.ClipIds!.Split(' ').Contains(id)) return;
            State.ClipIds = extend ? State.ClipIds + " " + id : id;
            State.ClipDepth = extend ? State.ClipDepth + 1 : 1;
            State.ClipRectangle = nested ? null : rectangle;
        }

        /// <summary>Removes an area from the clip.</summary>
        internal void ExcludeClip(string pathData) {
            // The area is cut out of a rectangle around the whole view with even-odd filling.
            string outside = RectanglePath(ViewLeft - ViewWidth, ViewTop - ViewHeight, ViewLeft + 2 * ViewWidth, ViewTop + 2 * ViewHeight);
            SetClip(outside + pathData, null, nested: State.ClipIds != null, evenOdd: true);
        }

        internal string ToSvg(double widthPoints, double heightPoints) {
            double shrink = Math.Min(1D, MaximumPagePoints / Math.Max(1D, Math.Max(widthPoints, heightPoints)));
            (widthPoints, heightPoints) = (widthPoints * shrink, heightPoints * shrink);
            var svg = new StringBuilder(_body.Length + _definitions.Length + 256);
            svg.Append("<svg xmlns=\"http://www.w3.org/2000/svg\" width=\"").Append(Number(widthPoints)).Append("pt\" height=\"")
                .Append(Number(heightPoints)).Append("pt\" viewBox=\"").Append(Number(ViewLeft)).Append(' ').Append(Number(ViewTop))
                .Append(' ').Append(Number(ViewWidth)).Append(' ').Append(Number(ViewHeight))
                .Append("\" preserveAspectRatio=\"none\" overflow=\"hidden\"");
            // Hosts that only get the SVG can still report what is missing.
            if (Omitted != null) svg.Append(' ').Append(OmittedAttribute).Append(Omitted).Append('"');
            svg.Append(">\n");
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
        text = CleanText(ResolveSymbols(state.Font.FaceName, text));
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
        double centerX = left + width / 2D, centerY = baseline - size / 2D;
        if (!canvas.Muted) canvas.PlaceShape((centerX, centerY, centerX, centerY));
        // An opaque background mode paints the character cells in the background colour before the glyphs.
        if (state.BackgroundMode == 2) AddBar(baseline - size * 0.905D, size * 1.117D, state.BackgroundColor, 1D);

        bool staggered = verticalAdvances != null && verticalAdvances.Count == text.Length && verticalAdvances.Any(advance => advance != 0);
        double highest = 0, lowest = 0, rise = 0;
        for (int index = 0; staggered && index < text.Length; index++) {
            (highest, lowest) = (Math.Min(highest, rise), Math.Max(lowest, rise));
            rise += verticalAdvances![index] * signedVerticalScale;
        }
        // An advance of zero moves nothing but its character is still drawn. Text outside the picture is not written; the SVG reader counts it as content it cannot draw.
        bool visible = rotation.Length != 0 || left < canvas.ViewLeft + canvas.ViewWidth && left + (width > 0 ? width * 1.5D : size * 0.5D) > canvas.ViewLeft &&
            baseline + highest - size < canvas.ViewTop + canvas.ViewHeight && baseline + lowest + size * 0.05D > canvas.ViewTop;
        var element = new StringBuilder();
        element.Append("<text x=\"");
        int first = 0, last = text.Length;
        if (advances != null && total > 0 && text.Length == advances.Count) {
            var positions = new double[text.Length + 1];
            positions[0] = start;
            for (int index = 0; index < text.Length; index++) positions[index + 1] = positions[index] + advances[index] * baselineScale;
            if (rotation.Length == 0) {
                // Narrow marks fill only a part of the cell the picture gives them.
                double RightEdge(int index) => ".,:;'|!".IndexOf(text[index]) < 0 ? positions[index + 1] : Math.Min(positions[index + 1], positions[index] + size * 0.4D);
                while (first < last && RightEdge(first) <= canvas.ViewLeft) first++;
                while (last > first && positions[last - 1] >= canvas.ViewLeft + canvas.ViewWidth) last--;
                visible &= last > first;
            }
            for (int index = first; index < last; index++) {
                if (index > first) element.Append(' ');
                element.Append(Number(positions[index]));
            }
        } else {
            element.Append(Number(start));
        }
        element.Append("\" y=\"");
        if (staggered) {
            double offset = 0;
            for (int index = 0; index < last; index++) {
                if (index > first) element.Append(' ');
                if (index >= first) element.Append(Number(baseline + offset * signedVerticalScale));
                offset += verticalAdvances![index];
            }
        } else {
            element.Append(Number(baseline));
        }
        element.Append('"').Append(rotation);
        element.Append(" font-family=\"").Append(EscapeXml(TextFamily(font.FaceName, text))).Append('"');
        element.Append(" font-size=\"").Append(Number(size)).Append('"');
        if (font.Weight >= 600) element.Append(" font-weight=\"bold\"");
        if (font.Italic) element.Append(" font-style=\"italic\"");
        if (anchor != "start") element.Append(" text-anchor=\"").Append(anchor).Append('"');
        element.Append(" fill=\"").Append(Color(canvas.Paint(state.TextColor))).Append('"').Append(OpacityAttribute("fill-opacity", state.TextOpacity)).Append(" xml:space=\"preserve\">").Append(EscapeXml(text.Substring(first, last - first))).Append("</text>");
        if (!blank && visible) canvas.AddElement(element.ToString());

        // Decorations are drawn as filled bars: the SVG drawing reader does not paint text-decoration.
        double thickness = Math.Max(size * 0.05D, 0.5D);
        if (font.Underline) AddBar(baseline + size * 0.1D, thickness, state.TextColor, state.TextOpacity);
        if (font.StrikeOut) AddBar(baseline - size * 0.28D, thickness, state.TextColor, state.TextOpacity);

        if (updatePosition) state.Position = (x + logicalAdvance, y + (staggered ? Sum(verticalAdvances!) : 0));

        void AddBar(double top, double height, int color, double opacity) => canvas.AddElement("<rect x=\"" + Number(left) + "\" y=\"" + Number(top) +
            "\" width=\"" + Number(width) + "\" height=\"" + Number(height) + "\"" + rotation + " fill=\"" + Color(canvas.Paint(color)) + "\"" + OpacityAttribute("fill-opacity", opacity) + "/>");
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

    private static void WriteInt32(byte[] target, int offset, int value) {
        target[offset] = (byte)value;
        target[offset + 1] = (byte)(value >> 8);
        target[offset + 2] = (byte)(value >> 16);
        target[offset + 3] = (byte)(value >> 24);
    }

    private static MetafileBrush StockBrush(int index) => index switch {
        0 => new MetafileBrush { Color = 0xFFFFFF },
        1 => new MetafileBrush { Color = 0xC0C0C0 },
        2 => new MetafileBrush { Color = 0x808080 },
        3 => new MetafileBrush { Color = 0x404040 },
        4 => new MetafileBrush { Color = 0 },
        _ => new MetafileBrush { IsNull = true }
    };
}
