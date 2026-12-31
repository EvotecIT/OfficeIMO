using System.Text;

namespace OfficeIMO.Drawing;

internal static partial class OfficeMetafileSvgConverter {
    private const uint EmfPlusSignature = 0x2B464D45;

    /// <summary>Finds the EMF+ header, and whether the file also draws the whole picture with EMF records.</summary>
    private static bool TryFindEmfPlus(byte[] data, out bool hasFallback) {
        hasFallback = false;
        int offset = 0;
        // The EMF+ header comes in the first comment that carries EMF+ records, near the start.
        for (int record = 0; record < 64 && offset <= data.Length - 16; record++) {
            int type = ReadInt32(data, offset), size = ReadInt32(data, offset + 4);
            if (size < 8 || size > data.Length - offset) return false;
            if (IsEmfPlusComment(data, offset, type, size)) {
                if (size < 28 || ReadUInt16(data, offset + 16) != 0x4001) return false;
                hasFallback = (ReadUInt16(data, offset + 18) & 1) != 0;
                return true;
            }
            offset += size;
        }
        return false;
    }

    private static bool IsEmfPlusComment(byte[] data, int offset, int type, int size) =>
        type == 70 && size >= 16 && ReadUInt32(data, offset + 12) == EmfPlusSignature;

    /// <summary>Plays the EMF+ records that an EMF file carries in its comments.</summary>
    private sealed partial class EmfPlusPlayer {
        private const int ReplaceClip = 0, IntersectClip = 1, ExcludeClip = 4;
        private readonly SvgCanvas _canvas;
        private readonly object?[] _objects = new object?[256];
        private readonly List<(uint Index, PlusState State, int Previous)> _saved = new();
        // The last position of every saved index. An entry of the list knows the one before it with the same index.
        private readonly Dictionary<uint, int> _savedPositions = new();
        private PlusState _state = new();
        private double _dotsPerInch = 96D;
        private bool _started;
        private OfficeTextMeasurer? _measurer;
        private MemoryStream? _continued;
        private int _continuedSize;

        internal EmfPlusPlayer(SvgCanvas canvas) { _canvas = canvas; }

        /// <summary>The graphics state that Save and the containers keep. Clip and drawing attributes live in the device context.</summary>
        private sealed class PlusState {
            internal DeviceContext Context { get; set; } = new() { BackgroundMode = 1, TextAlign = 24 };
            internal Matrix World { get; set; } = Matrix.Identity;
            /// <summary>The transform of the open containers.</summary>
            internal Matrix Container { get; set; } = Matrix.Identity;
            /// <summary>Device pixels for one page unit.</summary>
            internal double PageScale { get; set; } = 1D;
            internal string? ContainerClipIds { get; set; }
            internal int ContainerClipDepth { get; set; }

            internal PlusState Clone() {
                var copy = (PlusState)MemberwiseClone();
                copy.Context = Context.Clone();
                return copy;
            }
        }

        /// <summary>Plays an EMF+ comment. Other records play for their state only while EMF+ records draw the picture.</summary>
        internal bool TryPlay(byte[] data, int offset, int type, int size) {
            if (!IsEmfPlusComment(data, offset, type, size)) return false;
            DeviceContext outer = _canvas.State;
            _canvas.Muted = false;
            _canvas.State = _state.Context;
            bool deviceRecords = false;
            try {
                int position = offset + 16;
                int end = (int)Math.Min(offset + size, offset + 12L + ReadUInt32(data, offset + 8));
                while (position <= end - 12) {
                    _canvas.Budget.CountRecord(_canvas.CancellationToken);
                    int function = ReadUInt16(data, position), flags = ReadUInt16(data, position + 2);
                    int recordSize = ReadInt32(data, position + 4), dataSize = ReadInt32(data, position + 8);
                    if (recordSize < 12 || recordSize > end - position || dataSize < 0 || dataSize > recordSize - 12) {
                        _canvas.Omit("damaged EMF+ record");
                        break;
                    }
                    // The EMF records after GetDC draw into the picture until the next EMF+ record.
                    deviceRecords = function == 0x4004;
                    try {
                        Play(function, flags, new Reader(_canvas, data, position + 12, position + 12 + dataSize));
                    } catch (InvalidDataException) when (_canvas.HasRoom) {
                        // One damaged record leaves the others readable, and the EMF records can take over.
                        _canvas.Omit("damaged EMF+ record");
                    }
                    position += recordSize;
                }
            } finally {
                _state.Context = _canvas.State;
                _canvas.State = outer;
                _canvas.Muted = _started && !deviceRecords;
            }
            return true;
        }

        /// <summary>Reads the fields of one record and never past its end.</summary>
        private sealed class Reader {
            private readonly byte[] _data;

            private readonly SvgCanvas _canvas;
            internal Reader(SvgCanvas canvas, byte[] data, int position, int end) { _canvas = canvas; _data = data; Position = position; End = end; }

            internal int Position { get; private set; }
            internal int End { get; }
            internal int Remaining => End - Position;

            private int Advance(int bytes) {
                if (bytes < 0 || bytes > Remaining) throw new InvalidDataException("The metafile ends inside a record.");
                int at = Position;
                Position += bytes;
                return at;
            }

            internal uint UInt32() => ReadUInt32(_data, Advance(4));
            internal int Int32() => ReadInt32(_data, Advance(4));
            internal int UInt16() => ReadUInt16(_data, Advance(2));
            internal double Single() => ReadSingle(_data, Advance(4));
            internal byte Byte() => _data[Advance(1)];

            internal byte[] Bytes(int count) {
                var bytes = new byte[count < 0 || count > Remaining ? throw new InvalidDataException("The metafile ends inside a record.") : count];
                Buffer.BlockCopy(_data, Advance(count), bytes, 0, count);
                return bytes;
            }

            internal Reader Part(int count) {
                int at = Advance(count);
                return new Reader(_canvas, _data, at, at + count);
            }

            /// <summary>An element count that the rest of the record has room for.</summary>
            internal int Count(int elementSize) {
                uint count = UInt32();
                if (count > (uint)(Remaining / elementSize)) throw new InvalidDataException("The metafile list is longer than its record.");
                return (int)count;
            }

            internal double[] Singles(int count) {
                var values = new double[count];
                for (int index = 0; index < count; index++) values[index] = Single();
                return values;
            }

            internal Matrix Matrix() => new(Single(), Single(), Single(), Single(), Single(), Single());

            internal PlusRectangle Rectangle(bool compact) => compact
                ? new PlusRectangle((short)UInt16(), (short)UInt16(), (short)UInt16(), (short)UInt16())
                : new PlusRectangle(Single(), Single(), Single(), Single());

            internal List<(double X, double Y)> Points(int count, bool compact, bool relative) {
                if (!_canvas.TryChargePoints(count)) throw new InvalidDataException("EMF+ points exceed the metafile work limit.");
                var points = new List<(double X, double Y)>(count);
                double x = 0, y = 0;
                for (int index = 0; index < count; index++) {
                    if ((index & 1023) == 0) _canvas.CancellationToken.ThrowIfCancellationRequested();
                    if (relative) (x, y) = (x + Packed(), y + Packed());
                    else if (compact) (x, y) = ((short)UInt16(), (short)UInt16());
                    else (x, y) = (Single(), Single());
                    points.Add((x, y));
                }
                return points;
            }

            // Seven bits in one byte, or fifteen bits in two when the first bit is set.
            private int Packed() {
                int first = Byte();
                if ((first & 0x80) == 0) return (first ^ 0x40) - 0x40;
                int value = (first & 0x7F) << 8 | Byte();
                return (value ^ 0x4000) - 0x4000;
            }
        }

        private readonly struct PlusRectangle {
            internal PlusRectangle(double x, double y, double width, double height) { X = x; Y = y; Width = width; Height = height; }
            internal double X { get; }
            internal double Y { get; }
            internal double Width { get; }
            internal double Height { get; }
        }

        private sealed class PlusBrush {
            /// <summary>0 solid, 1 hatch, 2 texture, 3 path gradient, 4 linear gradient.</summary>
            internal int Kind { get; set; }
            internal uint Color { get; set; }
            internal uint BackColor { get; set; }
            internal int Hatch { get; set; }
            internal int Wrap { get; set; }
            internal bool IgnoresWorld { get; set; }
            /// <summary>Whether colours are mixed as light.</summary>
            internal bool IsGammaCorrected { get; set; }
            internal PlusRectangle Bounds { get; set; }
            internal (double X, double Y) Center { get; set; }
            internal bool IsEllipse { get; set; }
            internal Matrix Transform { get; set; } = Matrix.Identity;
            internal List<(double Offset, uint Color)> Stops { get; set; } = new();
            /// <summary>The corners of a path gradient's boundary.</summary>
            internal List<(double X, double Y)>? Boundary { get; set; }
            internal uint[] BoundaryColors { get; set; } = Array.Empty<uint>();
            internal uint CenterColor { get; set; }
            /// <summary>The part of the boundary around the centre that has the centre colour.</summary>
            internal (double X, double Y) Focus { get; set; }
            /// <summary>How much of the centre colour, or which colour, a path gradient has on the way from the boundary to the centre.</summary>
            internal List<(double Position, double Factor, uint? Preset)> Blend { get; } = new();
        }

        private sealed class PlusPen {
            internal PlusBrush Brush { get; set; } = new();
            internal double Width { get; set; }
            internal int Unit { get; set; }
            internal int StartCap { get; set; }
            internal int EndCap { get; set; }
            internal PlusCap? StartShape { get; set; }
            internal PlusCap? EndShape { get; set; }
            internal int DashCap { get; set; }
            internal int Join { get; set; }
            internal double[]? Dashes { get; set; }
            internal double DashOffset { get; set; }
            /// <summary>Parallel lines that are not drawn.</summary>
            internal string? Unsupported { get; set; }
        }

        private sealed class PlusPath {
            internal List<(double X, double Y)> Points { get; set; } = new();
            internal byte[] Types { get; set; } = Array.Empty<byte>();
        }

        private sealed class PlusRegion {
            internal PlusRectangle? Rectangle { get; set; }
            internal PlusPath? Path { get; set; }
            internal bool IsInfinite { get; set; }
            /// <summary>A combination of regions other than nested intersections.</summary>
            internal bool IsUnsupported { get; set; }
            internal List<PlusRegion>? Intersection { get; set; }
        }

        private sealed class PlusImage {
            internal string? Uri { get; set; }
            internal string? Picture { get; set; }
            /// <summary>Units of the inner picture's view box for one of its device pixels.</summary>
            internal PictureSize PictureSize { get; set; } = PictureSize.Default;
            internal int Width { get; set; }
            internal int Height { get; set; }
        }

        private sealed class PlusFont {
            internal double Size { get; set; }
            internal int Unit { get; set; }
            internal int Style { get; set; }
            internal string Family { get; set; } = "Arial";
        }

        private sealed class PlusFormat {
            internal int Alignment { get; set; }
            internal int LineAlignment { get; set; }
            internal bool NoWrap { get; set; }
        }

        private void Play(int function, int flags, Reader reader) {
            bool compact = (flags & 0x4000) != 0, relative = (flags & 0x0800) != 0;
            if (_continued != null && function != 0x4008) _continued = null;
            switch (function) {
                case 0x4001: // Header
                    _started = true;
                    if (reader.Remaining >= 16) {
                        reader.UInt32();
                        reader.UInt32();
                        uint dotsPerInch = reader.UInt32();
                        if (dotsPerInch is > 0 and <= 10000) _dotsPerInch = dotsPerInch;
                    }
                    break;
                case 0x4008: ReadObject(flags, reader); break;
                case 0x4009: { // Clear
                    uint color = reader.UInt32();
                    _canvas.Clear(opaque: color >> 24 == 255);
                    FillPath(RectanglePath(_canvas.ViewLeft, _canvas.ViewTop, _canvas.ViewLeft + _canvas.ViewWidth, _canvas.ViewTop + _canvas.ViewHeight),
                        new PlusBrush { Color = color });
                    break;
                }
                case 0x400A: { // FillRects
                    PlusBrush? brush = Brush(flags, reader.UInt32());
                    for (int count = reader.Count(compact ? 8 : 16); count > 0; count--) FillPath(BoxPath(reader.Rectangle(compact)), brush);
                    break;
                }
                case 0x400B: // DrawRects
                    for (int count = reader.Count(compact ? 8 : 16); count > 0; count--) StrokePath(BoxPath(reader.Rectangle(compact)), Get<PlusPen>(flags));
                    break;
                case 0x400C: { // FillPolygon
                    PlusBrush? brush = Brush(flags, reader.UInt32());
                    FillPath(PolyPath(_canvas, ReadPoints(), close: true), brush);
                    break;
                }
                case 0x400D: // DrawLines
                    StrokePath(PolyPath(_canvas, ReadPoints(), close: (flags & 0x2000) != 0), Get<PlusPen>(flags));
                    break;
                case 0x400E: { // FillEllipse
                    PlusBrush? brush = Brush(flags, reader.UInt32());
                    FillPath(Ellipse(reader.Rectangle(compact)), brush);
                    break;
                }
                case 0x400F: StrokePath(Ellipse(reader.Rectangle(compact)), Get<PlusPen>(flags)); break; // DrawEllipse
                case 0x4010: { // FillPie
                    PlusBrush? brush = Brush(flags, reader.UInt32());
                    FillPath(Arc(reader.Single(), reader.Single(), reader.Rectangle(compact), pie: true), brush);
                    break;
                }
                case 0x4011: // DrawPie
                case 0x4012: // DrawArc
                    StrokePath(Arc(reader.Single(), reader.Single(), reader.Rectangle(compact), pie: function == 0x4011), Get<PlusPen>(flags));
                    break;
                case 0x4013: { // FillRegion
                    PlusBrush? brush = Brush(flags, reader.UInt32());
                    if (Get<PlusRegion>(flags) is { } region) {
                        if (region.Path != null || region.Rectangle != null) FillPath(RegionPath(region), brush);
                        else _canvas.Omit("EMF+ FillRegion");
                    }
                    break;
                }
                case 0x4014: { // FillPath
                    PlusBrush? brush = Brush(flags, reader.UInt32());
                    if (Get<PlusPath>(flags) is { } path) FillPath(PathData(path), brush);
                    break;
                }
                case 0x4015: { // DrawPath
                    var pen = Get<PlusPen>((int)reader.UInt32());
                    if (Get<PlusPath>(flags) is { } path) StrokePath(PathData(path), pen);
                    break;
                }
                case 0x4016: { // FillClosedCurve
                    PlusBrush? brush = Brush(flags, reader.UInt32());
                    double tension = reader.Single();
                    FillPath(Curve(ReadPoints(), tension, closed: true), brush);
                    break;
                }
                case 0x4017: { // DrawClosedCurve
                    double tension = reader.Single();
                    StrokePath(Curve(ReadPoints(), tension, closed: true), Get<PlusPen>(flags));
                    break;
                }
                case 0x4018: { // DrawCurve
                    double tension = reader.Single();
                    int first = reader.Int32(), segments = reader.Int32();
                    StrokePath(Curve(ReadPoints(), tension, closed: false, first, segments), Get<PlusPen>(flags));
                    break;
                }
                case 0x4019: { // DrawBeziers
                    List<(double X, double Y)> points = ReadPoints();
                    if (points.Count > 0) StrokePath(PolyPath(_canvas, new[] { points[0] }, close: false) + BezierPath(_canvas, points, 1), Get<PlusPen>(flags));
                    break;
                }
                case 0x401A: // DrawImage
                case 0x401B: { // DrawImagePoints
                    reader.UInt32();
                    reader.Int32();
                    PlusRectangle source = reader.Rectangle(compact: false);
                    ImageFrame frame;
                    if (function == 0x401A) {
                        PlusRectangle target = reader.Rectangle(compact);
                        frame = MapFrame(_canvas, target.X, target.Y, target.Width, target.Height);
                    } else {
                        List<(double X, double Y)> corners = ReadPoints();
                        if (corners.Count != 3) break;
                        frame = (_canvas.Map(corners[0].X, corners[0].Y), _canvas.Map(corners[1].X, corners[1].Y), _canvas.Map(corners[2].X, corners[2].Y));
                    }
                    if (Get<PlusImage>(flags) is { } image) DrawImage(image, source, frame);
                    break;
                }
                case 0x401C: { // DrawString
                    PlusBrush? brush = Brush(flags, reader.UInt32());
                    var format = Get<PlusFormat>((int)reader.UInt32());
                    int length = reader.Count(2);
                    PlusRectangle area = reader.Rectangle(compact: false);
                    var text = new StringBuilder(length);
                    for (int index = 0; index < length; index++) text.Append((char)reader.UInt16());
                    if (Get<PlusFont>(flags) is { } font) DrawString(text.ToString(), font, brush, format ?? new PlusFormat(), area);
                    break;
                }
                case 0x4036: DrawDriverString(flags, reader); break;
                case 0x4025: SaveState(reader.UInt32()); break; // Save
                case 0x4026: // Restore
                case 0x4029: RestoreState(reader.UInt32()); break; // EndContainer
                case 0x4027: { // BeginContainer
                    PlusRectangle target = reader.Rectangle(compact: false), source = reader.Rectangle(compact: false);
                    BeginContainer(reader.UInt32());
                    if (source.Width == 0 || source.Height == 0) break;
                    double sx = target.Width / source.Width, sy = target.Height / source.Height, unit = UnitPixels(flags & 0xFF);
                    _state.Container = Matrix.Then(new Matrix(sx / unit, 0, 0, sy / unit, target.X - source.X * sx, target.Y - source.Y * sy), _state.Container);
                    _state.PageScale = unit;
                    UpdateTransform();
                    break;
                }
                case 0x4028: BeginContainer(reader.UInt32()); break;
                case 0x402A: SetWorld(reader.Matrix()); break;
                case 0x402B: SetWorld(Matrix.Identity); break;
                case 0x402C: MultiplyWorld(reader.Matrix(), flags); break;
                case 0x402D: MultiplyWorld(new Matrix(1, 0, 0, 1, reader.Single(), reader.Single()), flags); break;
                case 0x402E: MultiplyWorld(new Matrix(reader.Single(), 0, 0, reader.Single(), 0, 0), flags); break;
                case 0x402F: {
                    double angle = reader.Single() * Math.PI / 180D;
                    MultiplyWorld(new Matrix(Math.Cos(angle), Math.Sin(angle), -Math.Sin(angle), Math.Cos(angle), 0, 0), flags);
                    break;
                }
                case 0x4030: { // SetPageTransform
                    double scale = (reader.Remaining >= 4 ? reader.Single() : 1D) * UnitPixels(flags & 0xFF);
                    if (scale > 0) _state.PageScale = scale;
                    UpdateTransform();
                    break;
                }
                case 0x4031: ResetClip(); break;
                case 0x4032: { // SetClipRect
                    var region = new PlusRegion { Rectangle = reader.Rectangle(compact: false) };
                    CombineClip(region, flags >> 8 & 0xF);
                    break;
                }
                case 0x4033: // SetClipPath
                    if (Get<PlusPath>(flags) is { } clip) CombineClip(new PlusRegion { Path = clip }, flags >> 8 & 0xF);
                    break;
                case 0x4034: // SetClipRegion
                    if (Get<PlusRegion>(flags) is { } clipRegion) CombineClip(clipRegion, flags >> 8 & 0xF);
                    break;
                case 0x4035: // OffsetClip
                    if ((reader.Single() != 0 || reader.Single() != 0) && _canvas.State.ClipIds != null) _canvas.Omit("EMF+ OffsetClip");
                    break;
                case 0x4037: _canvas.Omit("EMF+ StrokeFillPath"); break;
                case 0x4039:
                case 0x403A: _canvas.Omit("EMF+ terminal server records"); break;
            }

            List<(double X, double Y)> ReadPoints() => reader.Points(reader.Count(relative ? 2 : compact ? 4 : 8), compact, relative);
        }

        private T? Get<T>(int index) where T : class => _objects[index & 0xFF] as T;

        private PlusBrush? Brush(int flags, uint value) => (flags & 0x8000) != 0 ? new PlusBrush { Color = value } : Get<PlusBrush>((int)value);

        private double UnitPixels(int unit) => unit switch {
            3 => _dotsPerInch / 72D,
            4 => _dotsPerInch,
            5 => _dotsPerInch / 300D,
            6 => _dotsPerInch / 25.4D,
            _ => 1D
        };

        private PlusState Snapshot() {
            _state.Context = _canvas.State;
            return _state.Clone();
        }

        private void SaveState(uint index) {
            _canvas.ChargeSavedState();
            _saved.Add((index, Snapshot(), _savedPositions.TryGetValue(index, out int previous) ? previous : -1));
            _savedPositions[index] = _saved.Count - 1;
        }

        /// <summary>Goes back to a saved state and drops it together with the states saved after it.</summary>
        private void RestoreState(uint index) {
            if (!_savedPositions.TryGetValue(index, out int position)) return;
            _state = _saved[position].State;
            _canvas.State = _state.Context;
            _canvas.ReleaseSavedStates(_saved.Count - position);
            for (int last = _saved.Count - 1; last >= position; last--) {
                (uint dropped, _, int previous) = _saved[last];
                if (previous < 0) _savedPositions.Remove(dropped);
                else _savedPositions[dropped] = previous;
                _saved.RemoveAt(last);
            }
        }

        private void BeginContainer(uint index) {
            SaveState(index);
            _state.Container = _canvas.State.World;
            _state.World = Matrix.Identity;
            _state.PageScale = 1D;
            _state.ContainerClipIds = _canvas.State.ClipIds;
            _state.ContainerClipDepth = _canvas.State.ClipDepth;
            UpdateTransform();
        }

        private void SetWorld(Matrix world) {
            _state.World = world;
            UpdateTransform();
        }

        private void MultiplyWorld(Matrix matrix, int flags) =>
            SetWorld((flags & 0x2000) != 0 ? Matrix.Then(_state.World, matrix) : Matrix.Then(matrix, _state.World));

        private void UpdateTransform() {
            double scale = _state.PageScale;
            _canvas.State.World = Matrix.Then(Matrix.Then(_state.World, new Matrix(scale, 0, 0, scale, 0, 0)), _state.Container);
        }

        private void ResetClip() {
            _canvas.SetClip(null, null, nested: false);
            _canvas.State.ClipIds = _state.ContainerClipIds;
            _canvas.State.ClipDepth = _state.ContainerClipDepth;
        }

        private void CombineClip(PlusRegion region, int mode) {
            if (region.IsUnsupported) {
                _canvas.Omit("EMF+ combined clip region");
                return;
            }
            bool unclipped = _canvas.State.ClipIds == null;
            if (mode == ReplaceClip) ResetClip();
            else if (mode == ExcludeClip && !region.IsInfinite && region.Intersection == null) {
                _canvas.ExcludeClip(RegionPath(region));
                return;
            } else if (mode == 2 && unclipped) return;
            else if (mode != IntersectClip) {
                _canvas.Omit("EMF+ combined clip region");
                return;
            }
            Intersect(region);
        }

        private void Intersect(PlusRegion region) {
            // Short records can select one large stored region again and again, also one that clips nothing.
            if (!_canvas.TryChargePoints(1) || region.IsInfinite) return;
            if (region.Intersection != null) {
                foreach (PlusRegion part in region.Intersection) Intersect(part);
                return;
            }
            (double, double, double, double)? box = region.Rectangle is { } area
                ? MappedAxisRectangle(_canvas, area.X, area.Y, area.X + area.Width, area.Y + area.Height) : null;
            _canvas.IntersectClip(RegionPath(region), box, evenOdd: region.Path != null);
        }

        private string RegionPath(PlusRegion region) {
            string path = region.Rectangle is { } area ? BoxPath(area) : region.Path != null ? PathData(region.Path) : string.Empty;
            return path.Length == 0 ? "M0 0Z" : path;
        }

        private string BoxPath(PlusRectangle area) => MappedRectanglePath(_canvas, area.X, area.Y, area.X + area.Width, area.Y + area.Height);

        private string Ellipse(PlusRectangle area) => EllipsePath(_canvas, area.X, area.Y, area.X + area.Width, area.Y + area.Height);

        /// <summary>An arc of an ellipse; its angles are those of the rays through the end points.</summary>
        private string Arc(double startAngle, double sweepAngle, PlusRectangle area, bool pie) {
            double rx = area.Width / 2D, ry = area.Height / 2D, cx = area.X + rx, cy = area.Y + ry;
            if (rx <= 0 || ry <= 0 || sweepAngle == 0) return string.Empty;
            double sweep = ClampSweep(sweepAngle * Math.PI / 180D);
            double from = Parameter(startAngle * Math.PI / 180D), to = Parameter(startAngle * Math.PI / 180D + sweep);
            if (Math.Abs(sweep) >= 2D * Math.PI - 1e-9) {
                to = from + sweep;
            } else if (sweep > 0) {
                while (to <= from) to += 2D * Math.PI;
            } else {
                while (to >= from) to -= 2D * Math.PI;
            }
            string path = ArcPath(_canvas, cx, cy, rx, ry, from, to - from, "M");
            return pie ? path + PolyPath(_canvas, new[] { (cx, cy) }, close: true, startCommand: "L") : path;

            double Parameter(double angle) => Math.Atan2(Math.Sin(angle) * rx, Math.Cos(angle) * ry);
        }

        /// <summary>A cardinal spline through the points.</summary>
        private string Curve(List<(double X, double Y)> points, double tension, bool closed, int first = 0, int segments = int.MaxValue) {
            int count = points.Count;
            if (count < 2) return string.Empty;
            int last = closed ? count : count - 1;
            if (first < 0 || first >= last || segments <= 0) return string.Empty;
            last = (int)Math.Min(last, (long)first + segments);
            var curve = new List<(double X, double Y)> { points[first] };
            for (int index = first; index < last; index++) {
                (double X, double Y) start = At(index), end = At(index + 1), before = At(index - 1), after = At(index + 2);
                double factor = tension / 3D;
                curve.Add((start.X + (end.X - before.X) * factor, start.Y + (end.Y - before.Y) * factor));
                curve.Add((end.X - (after.X - start.X) * factor, end.Y - (after.Y - start.Y) * factor));
                curve.Add(end);
            }
            return PolyPath(_canvas, new[] { curve[0] }, close: false) + BezierPath(_canvas, curve, 1) + (closed ? "Z" : string.Empty);

            (double X, double Y) At(int index) => points[closed ? (index + count) % count : Math.Max(0, Math.Min(count - 1, index))];
        }

        private string PathData(PlusPath path) {
            // Short records can draw one long stored path again and again, also with a pen or brush that shows nothing.
            if (!_canvas.TryChargePoints(path.Points.Count)) return string.Empty;
            var data = new StringBuilder();
            for (int index = 0; index < path.Points.Count; index++) {
                int type = path.Types[index] & 7;
                if (type == 3 && index > 0 && index + 2 < path.Points.Count) {
                    data.Append(BezierPath(_canvas, path.Points.GetRange(index, 3), 0));
                    index += 2;
                } else {
                    data.Append(PolyPath(_canvas, new[] { path.Points[index] }, close: false, startCommand: type == 0 || index == 0 ? "M" : "L"));
                }
                if ((path.Types[index] & 0x80) != 0) data.Append('Z');
            }
            return data.ToString();
        }

        private void FillPath(string path, PlusBrush? brush) {
            if (brush == null || path.Length == 0) return;
            if (brush.Kind == 3) {
                FillPathGradient(path, brush);
                return;
            }
            if (Paint(brush) is not { } paint) return;
            _canvas.AddElement("<path d=\"" + path + "\" fill=\"" + paint.Value + "\"" + OpacityAttribute("fill-opacity", paint.Opacity) + " fill-rule=\"evenodd\" stroke=\"none\"/>");
        }

        private void StrokePath(string path, PlusPen? pen) {
            if (pen == null || path.Length == 0) return;
            if (pen.Unsupported != null) _canvas.Omit(pen.Unsupported);
            uint color = MainColor(pen.Brush);
            double opacity = (color >> 24) / 255D;
            if (opacity <= 0) return;
            double width = Math.Max(_canvas.Hairline, pen.Unit is 0 or 1 ? pen.Width * _canvas.LengthScale : pen.Width * UnitPixels(pen.Unit) * _canvas.OutputScale);
            // The line ends of SVG are the same on both sides and on every dash.
            int cap = pen.Dashes != null ? pen.DashCap : pen.StartCap;
            if (pen.StartShape != null || pen.EndShape != null || pen.StartCap != pen.EndCap || pen.StartCap > 2 || pen.Dashes != null && pen.StartCap != pen.DashCap) {
                StrokeWithCaps(path, pen, ColorRef(color), opacity, width, Join(pen.Join));
                return;
            }
            // Transparent lines are kept apart: joined into one path they would no longer darken where they cross.
            string attributes = " fill=\"none\"" + StrokeMarkup(_canvas, ColorRef(color), opacity, width, cap == 0 ? "butt" : cap == 1 ? "square" : "round",
                Join(pen.Join), pen.Dashes, width, pen.DashOffset);
            if (opacity >= 1D) _canvas.AddStroke(path, attributes, open: false);
            else _canvas.AddElement("<path d=\"" + path + "\"" + attributes + "/>");
        }

        /// <summary>One colour for a brush where a pattern or gradient cannot be used.</summary>
        private static uint MainColor(PlusBrush brush) => brush.Kind switch {
            1 => Blend(brush.BackColor, brush.Color, 0.5D),
            3 or 4 when brush.Stops.Count > 0 => Blend(brush.Stops[0].Color, brush.Stops[brush.Stops.Count - 1].Color, 0.5D),
            _ => brush.Color
        };

        private (string Value, double Opacity)? Paint(PlusBrush brush) {
            if (brush.Kind == 0) return (brush.Color >> 24) == 0 ? null : (Color(ColorRef(brush.Color)), (brush.Color >> 24) / 255D);
            if (brush.Kind == 1) return HatchPaint(brush);
            if (brush.Kind == 2) {
                _canvas.Omit("EMF+ texture brush");
                return null;
            }

            if (brush.Stops.Count == 0) return null;
            // Every shape writes all colours of the gradient; past the limit it takes one colour.
            if (!_canvas.TryChargePoints(brush.Stops.Count)) {
                uint average = MainColor(brush);
                return (Color(ColorRef(average)), (average >> 24) / 255D);
            }
            Matrix transform = BrushTransform(brush);
            double scale = _canvas.OutputScale;
            transform = Matrix.Then(transform, new Matrix(scale, 0, 0, scale, 0, 0));
            string spread = brush.Wrap == 4 ? "pad" : brush.Wrap is 1 or 3 ? "reflect" : "repeat";
            IEnumerable<GradientStop> stops = brush.Stops.Select(stop => new GradientStop(stop.Offset, ColorRef(stop.Color), (stop.Color >> 24) / 255D));
            PlusRectangle area = brush.Bounds;
            (double X, double Y) start = transform.Apply(area.X, area.Y), end = transform.Apply(area.X + area.Width, area.Y);
            // The colours run square to the lines of equal colour, which a skew turns away from the brush's own axis.
            double nx = transform.M22, ny = -transform.M21, length = nx * nx + ny * ny;
            double reach = length > 0 ? ((end.X - start.X) * nx + (end.Y - start.Y) * ny) / length : 0;
            (double X, double Y) stop1 = (start.X + nx * reach, start.Y + ny * reach);
            if (Math.Abs(stop1.X - start.X) < 0.01D && Math.Abs(stop1.Y - start.Y) < 0.01D) {
                uint color = MainColor(brush);
                return (Color(ColorRef(color)), (color >> 24) / 255D);
            }
            string linear = _canvas.AddDefinition(id => LinearGradient(id, start.X, start.Y, stop1.X, stop1.Y, spread, stops));
            return ("url(#" + linear + ")", 1D);
        }

        private (string Value, double Opacity)? HatchPaint(PlusBrush brush) {
            // Styles 6 to 17 are dot rasters of a given density, the first ones lines; the rest are textures close to a half tone.
            double[] densities = { 0.05, 0.1, 0.2, 0.25, 0.3, 0.4, 0.5, 0.6, 0.7, 0.75, 0.8, 0.9 };
            int style = brush.Hatch;
            (int Lines, double Weight, int Size) lines = style switch {
                >= 0 and <= 5 => (style, 1, 8),
                18 => (2, 1, 4), 19 => (3, 1, 4), 20 => (2, 2, 4), 21 => (3, 2, 4), 22 => (2, 3, 8), 23 => (3, 3, 8),
                24 => (1, 1, 4), 25 => (0, 1, 4), 26 => (1, 1, 2), 27 => (0, 1, 2), 28 => (1, 2, 4), 29 => (0, 2, 4),
                _ => (-1, 0, 0)
            };
            if (lines.Lines < 0 || !_canvas.TryChargePattern()) {
                uint mixed = Blend(brush.BackColor, brush.Color, style is >= 6 and <= 17 ? densities[style - 6] : 0.5D);
                return (mixed >> 24) == 0 ? null : (Color(ColorRef(mixed)), (mixed >> 24) / 255D);
            }
            double pixel = Math.Max(_canvas.Hairline, Math.Sqrt(_canvas.ViewWidth * _canvas.ViewHeight / (6000D * lines.Size * lines.Size)));
            double size = lines.Size * pixel;
            string tile = (brush.BackColor >> 24) == 0 ? string.Empty : "<rect width=\"" + Number(size) + "\" height=\"" + Number(size) + "\" fill=\"" +
                Color(ColorRef(brush.BackColor)) + "\"" + OpacityAttribute("fill-opacity", (brush.BackColor >> 24) / 255D) + "/>";
            tile += HatchLines(lines.Lines, size, lines.Weight * pixel, Color(ColorRef(brush.Color)), OpacityAttribute("stroke-opacity", (brush.Color >> 24) / 255D));
            return ("url(#" + AddPattern(_canvas, size, size, tile) + ")", 1D);
        }

        private void DrawImage(PlusImage image, PlusRectangle source, ImageFrame frame) {
            if (image.Picture != null) {
                if (source.Width <= 0 || source.Height <= 0 || PlaceMarkup(frame) is not { } place) return;
                // The inner picture adds its own levels to the ones around it. Checked before the picture is copied.
                int nesting = image.PictureSize.Nesting + (place.Transform.Length == 0 ? 1 : 2);
                if (!_canvas.HasRoomFor(nesting)) return;
                // The definitions of the inner picture get names of their own.
                string prefix = _canvas.NextPrefix();
                string inner = image.Picture.Replace(" id=\"", " id=\"" + prefix).Replace("url(#", "url(#" + prefix);
                // The source rectangle selects the part of the inner picture to show, in its device pixels.
                int attributes = inner.IndexOf(" preserveAspectRatio=", StringComparison.Ordinal);
                double scale = image.PictureSize.Scale;
                string element = "<svg" + place.Position + " viewBox=\"" + Number(source.X * scale) + " " + Number(source.Y * scale) + " " +
                    Number(source.Width * scale) + " " + Number(source.Height * scale) + "\"" + inner.Substring(attributes);
                _canvas.AddElement(place.Transform.Length == 0 ? element : "<g" + place.Transform + ">" + element + "</g>", nesting);
                return;
            }
            if (image.Uri == null || source.Width <= 0 || source.Height <= 0) return;
            if (ImageMarkup(image.Uri, image.Width, image.Height, source.X, source.Y, source.Width, source.Height, frame, 1D) is { } markup) _canvas.AddElement(markup);
        }

        /// <summary>The font height in world units.</summary>
        private double FontSize(PlusFont font) =>
            // A size in pixels follows the page and world transforms like one in world units.
            font.Unit is 0 or 1 or 2 ? font.Size : font.Size * UnitPixels(font.Unit) * _canvas.OutputScale / _canvas.LengthScale;

        private void SelectFont(PlusFont font, double size, uint color) {
            DeviceContext context = _canvas.State;
            context.Font = new MetafileFont {
                Height = -size, FaceName = font.Family, Weight = (font.Style & 1) != 0 ? 700 : 400, Italic = (font.Style & 2) != 0,
                Underline = (font.Style & 4) != 0, StrikeOut = (font.Style & 8) != 0
            };
            context.TextColor = ColorRef(color);
            context.TextOpacity = (color >> 24) / 255D;
        }

        private void DrawString(string text, PlusFont font, PlusBrush? brush, PlusFormat format, PlusRectangle area) {
            double size = FontSize(font);
            uint color = brush == null ? 0 : MainColor(brush);
            if (size <= 0 || (color >> 24) == 0) return;
            SelectFont(font, size, color);
            // Text starts a sixth of the font size inside its rectangle.
            double padding = size / 6D, lineHeight = size * 1.15D;
            OfficeTextMeasurer measurer = _measurer ??= OfficeTextMeasurer.Create();
            OfficeTextMeasurementStyle style = measurer.CreateStyle(new OfficeFontInfo(font.Family, 72D, (font.Style & 1) != 0 ? OfficeFontStyle.Bold : OfficeFontStyle.Regular), 72D);
            double width = area.Width - 2D * padding, space = Measure(" ");
            var lines = new List<string>();
            foreach (string paragraph in text.Replace("\r\n", "\n").Replace('\r', '\n').Split('\n')) {
                if (format.NoWrap || width <= 0) {
                    lines.Add(paragraph);
                    continue;
                }
                var line = new StringBuilder();
                double used = 0;
                foreach (string word in paragraph.Split(' ')) {
                    double next = Measure(word);
                    if (line.Length > 0 && used + space + next > width * 1.02D) {
                        lines.Add(line.ToString());
                        line.Clear();
                    }
                    if (line.Length > 0) {
                        line.Append(' ');
                        next += used + space;
                    }
                    line.Append(word);
                    used = next;
                }
                lines.Add(line.ToString());
            }

            double x = format.Alignment switch { 1 => area.X + area.Width / 2D, 2 => area.X + area.Width - padding, _ => area.X + padding };
            double free = area.Height - lines.Count * lineHeight;
            double y = area.Y + (format.LineAlignment switch { 1 => free / 2D, 2 => free, _ => 0D });
            _canvas.State.TextAlign = 24 | (format.Alignment == 1 ? 6 : format.Alignment == 2 ? 2 : 0);
            foreach (string line in lines) {
                DrawText(_canvas, x, y + size * 0.905D, line, null);
                y += lineHeight;
            }
            _canvas.State.TextAlign = 24;

            double Measure(string part) => part.Length == 0 ? 0 : measurer.MeasureWidth(part, style) / 72D * size;
        }

        private void DrawDriverString(int flags, Reader reader) {
            PlusBrush? brush = Brush(flags, reader.UInt32());
            int options = reader.Int32();
            bool transformed = reader.UInt32() != 0;
            int count = reader.Count(2);
            var text = new StringBuilder(count);
            for (int index = 0; index < count; index++) text.Append((char)reader.UInt16());
            bool realized = (options & 4) != 0;
            int positions = realized ? Math.Min(1, count) : count;
            if (positions * 8L > reader.Remaining) return;
            List<(double X, double Y)> points = reader.Points(positions, compact: false, relative: false);
            Matrix matrix = transformed && reader.Remaining >= 24 ? reader.Matrix() : Matrix.Identity;
            if (count == 0 || Get<PlusFont>(flags) is not { } font) return;
            if ((options & 1) == 0) {
                _canvas.Omit("EMF+ text by glyph index");
                return;
            }
            if ((options & 2) != 0) _canvas.Omit("EMF+ vertical text");
            uint color = brush == null ? 0 : MainColor(brush);
            double size = FontSize(font);
            if (size <= 0 || (color >> 24) == 0) return;
            SelectFont(font, size, color);

            DeviceContext context = _canvas.State;
            Matrix world = context.World;
            // The matrix turns each glyph about its own origin.
            bool turned = matrix.M11 != 1 || matrix.M12 != 0 || matrix.M21 != 0 || matrix.M22 != 1;
            if (turned) {
                for (int index = 0; index < points.Count; index++) {
                    context.World = Matrix.Then(new Matrix(matrix.M11, matrix.M12, matrix.M21, matrix.M22, points[index].X + matrix.Dx, points[index].Y + matrix.Dy), world);
                    DrawText(_canvas, 0, 0, realized ? text.ToString() : text[index].ToString(), null);
                }
                context.World = world;
                return;
            }
            List<double>? advances = null, rises = null;
            if (!realized) {
                advances = new List<double>(count);
                rises = new List<double>(count);
                for (int index = 0; index < count; index++) {
                    bool last = index == count - 1;
                    advances.Add(last ? size * 0.5D : points[index + 1].X - points[index].X);
                    rises.Add(last ? 0 : points[index + 1].Y - points[index].Y);
                }
                if (advances.Any(advance => advance < 0)) {
                    for (int index = 0; index < count; index++) DrawText(_canvas, points[index].X + matrix.Dx, points[index].Y + matrix.Dy, text[index].ToString(), null);
                    return;
                }
            }
            DrawText(_canvas, points[0].X + matrix.Dx, points[0].Y + matrix.Dy, text.ToString(), advances, rises);
        }

        private void ReadObject(int flags, Reader reader) {
            // A large object comes in several records that each give its total size.
            if ((flags & 0x8000) != 0) {
                int total = reader.Int32();
                if (_continued == null) {
                    _continued = new MemoryStream();
                    _continuedSize = total;
                }
                byte[] part = reader.Bytes(reader.Remaining);
                _continued.Write(part, 0, (int)Math.Max(0, Math.Min(part.Length, _continuedSize - _continued.Length)));
                if (_continued.Length < _continuedSize) return;
                reader = new Reader(_canvas, _continued.ToArray(), 0, (int)_continued.Length);
            } else if (_continued != null) {
                // The last part comes without the flag that marks the others.
                byte[] part = reader.Bytes(reader.Remaining);
                _continued.Write(part, 0, part.Length);
                reader = new Reader(_canvas, _continued.ToArray(), 0, (int)_continued.Length);
            }
            _continued = null;
            object? value = null;
            try {
                value = (flags >> 8 & 0x7F) switch {
                    1 => ReadBrush(reader),
                    2 => ReadPen(reader),
                    3 => ReadPath(reader),
                    4 => ReadRegion(reader),
                    5 => ReadImage(reader),
                    6 => ReadFont(reader),
                    7 => ReadFormat(reader),
                    _ => null
                };
            } catch (InvalidDataException) {
                _canvas.Omit("unreadable EMF+ object");
            }
            _objects[flags & 0xFF] = value;
        }

        private PlusBrush ReadBrush(Reader reader) {
            reader.UInt32();
            var brush = new PlusBrush { Kind = reader.Int32() };
            switch (brush.Kind) {
                case 0: brush.Color = reader.UInt32(); break;
                case 1:
                    brush.Hatch = reader.Int32();
                    brush.Color = reader.UInt32();
                    brush.BackColor = reader.UInt32();
                    break;
                case 3: ReadPathGradient(reader, brush); break;
                case 4: {
                    int data = reader.Int32();
                    brush.Wrap = reader.Int32();
                    brush.Bounds = reader.Rectangle(compact: false);
                    uint start = reader.UInt32(), end = reader.UInt32();
                    reader.UInt32();
                    reader.UInt32();
                    if ((data & 2) != 0) brush.Transform = reader.Matrix();
                    brush.IgnoresWorld = (data & 0x100) != 0;
                    brush.IsGammaCorrected = (data & 0x80) != 0;
                    ReadStops(reader, brush, data, start, end);
                    break;
                }
            }
            return brush;
        }

        /// <summary>Reads preset colours or blend factors between two colours.</summary>
        private static void ReadStops(Reader reader, PlusBrush brush, int data, uint start, uint end) {
            if ((data & 4) != 0) {
                int count = reader.Count(8);
                double[] positions = reader.Singles(count);
                foreach (double position in positions) brush.Stops.Add((position, reader.UInt32()));
            } else if ((data & 0x18) != 0) {
                int count = reader.Count(8);
                double[] positions = reader.Singles(count), factors = reader.Singles(count);
                for (int index = 0; index < count; index++) {
                    double factor = Math.Max(0, Math.Min(1, factors[index]));
                    brush.Stops.Add((positions[index], brush.IsGammaCorrected ? BlendLight(start, end, factor) : Blend(start, end, factor)));
                }
            }
            if (brush.Stops.Count < 2) {
                brush.Stops.Clear();
                brush.Stops.Add((0, start));
                brush.Stops.Add((1, end));
            }
            if (!brush.IsGammaCorrected) return;
            brush.Stops = CorrectGamma(brush.Stops);
        }

        private void ReadPathGradient(Reader reader, PlusBrush brush) {
            int data = reader.Int32();
            brush.Wrap = reader.Int32();
            uint center = reader.UInt32();
            brush.Center = (reader.Single(), reader.Single());
            var surrounding = new uint[reader.Count(4)];
            for (int index = 0; index < surrounding.Length; index++) surrounding[index] = reader.UInt32();
            if (surrounding.Length == 0) surrounding = new[] { center };
            List<(double X, double Y)> boundary;
            if ((data & 1) != 0) {
                PlusPath path = ReadPath(reader.Part(reader.Int32()));
                brush.IsEllipse = path.Points.Count == 13 && path.Types.Skip(1).All(type => (type & 7) == 3);
                boundary = Flatten(path);
            } else {
                boundary = reader.Points(reader.Count(8), compact: false, relative: false);
            }
            // The first corner often comes again at the end.
            if (boundary.Count > 1 && boundary[0] == boundary[boundary.Count - 1]) boundary.RemoveAt(boundary.Count - 1);
            if (boundary.Count == 0) return;
            double left = boundary.Min(point => point.X), top = boundary.Min(point => point.Y);
            brush.Bounds = new PlusRectangle(left, top, boundary.Max(point => point.X) - left, boundary.Max(point => point.Y) - top);
            if ((data & 2) != 0) brush.Transform = reader.Matrix();
            brush.IgnoresWorld = (data & 0x100) != 0;
            brush.IsGammaCorrected = (data & 0x80) != 0;
            brush.CenterColor = center;
            SetBoundary(brush, boundary, surrounding);
            if ((data & 4) != 0) {
                int count = reader.Count(8);
                double[] positions = reader.Singles(count);
                foreach (double position in positions) brush.Blend.Add((position, 0D, reader.UInt32()));
            } else if ((data & 8) != 0) {
                int count = reader.Count(8);
                double[] positions = reader.Singles(count), factors = reader.Singles(count);
                for (int index = 0; index < count; index++) brush.Blend.Add((positions[index], Math.Max(0, Math.Min(1, factors[index])), null));
            }
            if (brush.Blend.Count < 2) {
                brush.Blend.Clear();
                brush.Blend.Add((0, 0, null));
                brush.Blend.Add((1, 1, null));
            }
            if ((data & 0x40) != 0 && reader.Int32() == 2) brush.Focus = (reader.Single(), reader.Single());
            // One colour stands for the gradient on lines and text.
            uint edge = surrounding[0];
            for (int index = 1; index < surrounding.Length; index++) edge = Blend(edge, surrounding[index], 1D / (index + 1));
            brush.Stops.AddRange(PathStops(brush, edge));
        }

        private static List<(double X, double Y)> Flatten(PlusPath path) {
            const int Steps = 16;
            var points = new List<(double X, double Y)>();
            for (int index = 0; index < path.Points.Count; index++) {
                if ((path.Types[index] & 7) == 3 && index > 0 && index + 2 < path.Points.Count) {
                    for (int step = 1; step <= Steps; step++)
                        points.Add(OnCurve(path.Points[index - 1], path.Points[index], path.Points[index + 1], path.Points[index + 2], step / (double)Steps));
                    index += 2;
                } else {
                    points.Add(path.Points[index]);
                }
            }
            return points;
        }

        private PlusPen ReadPen(Reader reader) {
            reader.UInt32();
            reader.UInt32();
            int data = reader.Int32();
            var pen = new PlusPen { Unit = reader.Int32(), Width = reader.Single() };
            if ((data & 0x1) != 0) reader.Matrix();
            int start = (data & 0x2) != 0 ? reader.Int32() : 0, end = (data & 0x4) != 0 ? reader.Int32() : 0;
            if ((data & 0x8) != 0) pen.Join = reader.Int32();
            if ((data & 0x10) != 0) reader.Single();
            // NoAnchor is a flat end.
            (pen.StartCap, pen.EndCap) = (start == 0x10 ? 0 : start, end == 0x10 ? 0 : end);
            if ((data & 0x20) != 0) pen.Dashes = DashPattern(reader.Int32());
            if ((data & 0x40) != 0) pen.DashCap = reader.Int32();
            if ((data & 0x80) != 0) pen.DashOffset = reader.Single();
            if ((data & 0x100) != 0) {
                double[] dashes = reader.Singles(reader.Count(4));
                if (dashes.Length is > 0 and <= 64 && dashes.All(dash => dash >= 0)) pen.Dashes = dashes;
            }
            if ((data & 0x200) != 0) reader.Int32();
            if ((data & 0x400) != 0) {
                reader.Singles(reader.Count(4));
                pen.Unsupported = "EMF+ compound line";
            }
            if ((data & 0x800) != 0) pen.StartShape = ReadCap(reader.Part(reader.Int32()));
            if ((data & 0x1000) != 0) pen.EndShape = ReadCap(reader.Part(reader.Int32()));
            pen.Brush = ReadBrush(reader);
            return pen;
        }

        private static PlusPath ReadPath(Reader reader) {
            reader.UInt32();
            int count = reader.Int32(), flags = reader.Int32();
            // The shortest point takes two bytes and its type at least a part of one.
            if (count < 0 || count > reader.Remaining / 2) throw new InvalidDataException("The metafile path is longer than its record.");
            var path = new PlusPath { Points = reader.Points(count, (flags & 0x4000) != 0, (flags & 0x800) != 0), Types = new byte[count] };
            if ((flags & 0x1000) == 0) {
                path.Types = reader.Bytes(count);
                return path;
            }
            for (int index = 0; index < count;) {
                int run = reader.Byte() & 0x3F;
                byte type = reader.Byte();
                if (run == 0) throw new InvalidDataException("The metafile path has an empty run.");
                for (; run > 0 && index < count; run--) path.Types[index++] = type;
            }
            return path;
        }

        private static PlusRegion ReadRegion(Reader reader) {
            reader.UInt32();
            reader.UInt32();
            return ReadRegionNode(reader, 0);
        }

        private static PlusRegion ReadRegionNode(Reader reader, int depth) {
            if (depth > 64) throw new InvalidDataException("The metafile region is nested too deeply.");
            uint type = reader.UInt32();
            switch (type) {
                case 0x10000000: return new PlusRegion { Rectangle = reader.Rectangle(compact: false) };
                case 0x10000001: return new PlusRegion { Path = ReadPath(reader.Part(reader.Int32())) };
                case 0x10000002: return new PlusRegion { Path = new PlusPath() };
                case 0x10000003: return new PlusRegion { IsInfinite = true };
                case >= 1 and <= 5: {
                    PlusRegion first = ReadRegionNode(reader, depth + 1), second = ReadRegionNode(reader, depth + 1);
                    return new PlusRegion { Intersection = new List<PlusRegion> { first, second }, IsUnsupported = type != 1 || first.IsUnsupported || second.IsUnsupported };
                }
                default: throw new InvalidDataException("The metafile region has an unknown node.");
            }
        }

        private static PlusFont ReadFont(Reader reader) {
            reader.UInt32();
            var font = new PlusFont { Size = reader.Single(), Unit = reader.Int32(), Style = reader.Int32() };
            reader.UInt32();
            int length = reader.Count(2);
            var name = new StringBuilder();
            for (int index = 0; index < Math.Min(length, 256); index++) name.Append((char)reader.UInt16());
            if (name.Length > 0) font.Family = CleanText(name.ToString().TrimEnd('\0')).Trim();
            return font;
        }

        private static PlusFormat ReadFormat(Reader reader) {
            reader.UInt32();
            int flags = reader.Int32();
            reader.UInt32();
            return new PlusFormat { NoWrap = (flags & 0x1000) != 0, Alignment = reader.Int32(), LineAlignment = reader.Int32() };
        }

        private PlusImage? ReadImage(Reader reader) {
            reader.UInt32();
            int kind = reader.Int32();
            if (kind == 2) {
                reader.Int32();
                int size = reader.Int32();
                return ReadPicture(reader.Bytes(size > 0 && size < reader.Remaining ? size : reader.Remaining));
            }
            OfficeRasterImage? raster = null;
            if (kind == 1) {
                int width = reader.Int32(), height = reader.Int32(), stride = reader.Int32(), format = reader.Int32();
                byte[] data = reader.UInt32() == 1 ? reader.Bytes(reader.Remaining) : Array.Empty<byte>();
                if (data.Length > 0) {
                    if (IsMetafile(data)) return ReadPicture(data);
                    if (_canvas.TryChargeBitmap(0, data.Length) && OfficeImageReader.TryIdentifyByContent(data, null, out OfficeImageInfo? info) && info != null &&
                        OfficeRasterGuards.TryEnsurePixelCount(info.Width, info.Height, out int pixels) && _canvas.TryChargeBitmap(pixels, 0)) {
                        raster = OfficeRasterImageDecoder.TryDecode(data, out OfficeRasterImage? decoded, cancellationToken: _canvas.CancellationToken) ? decoded : null;
                        // A photograph keeps its compressed form.
                        if (raster != null && info.Format == OfficeImageFormat.Jpeg)
                            return new PlusImage { Uri = "data:image/jpeg;base64," + Convert.ToBase64String(data), Width = info.Width, Height = info.Height };
                    }
                } else {
                    raster = ReadPixels(reader, width, height, stride, format);
                }
            }
            if (raster == null) {
                _canvas.Omit("unreadable bitmap");
                return null;
            }
            return new PlusImage { Uri = PngUri(raster), Width = raster.Width, Height = raster.Height };
        }

        private PlusImage? ReadPicture(byte[] data) {
            if (ConvertNested(data, _canvas, out PictureSize size) is { } picture) return new PlusImage { Picture = picture, PictureSize = size };
            _canvas.Omit(NestedPicture);
            return null;
        }

        private OfficeRasterImage? ReadPixels(Reader reader, int width, int height, int stride, int format) {
            int bits = format >> 8 & 0xFF;
            if (!OfficeRasterGuards.TryEnsurePixelCount(width, height, out int pixels) || !_canvas.TryChargeBitmap(pixels, 0)) return null;
            uint[] palette = Array.Empty<uint>();
            if (bits is 1 or 4 or 8) {
                reader.UInt32();
                palette = new uint[reader.Count(4)];
                for (int index = 0; index < palette.Length; index++) palette[index] = reader.UInt32();
            } else if (bits is not (24 or 32)) {
                return null;
            }
            if (stride < ((long)width * bits + 7) / 8 || (long)stride * (height - 1) + ((long)width * bits + 7) / 8 > reader.Remaining) return null;
            byte[] data = reader.Bytes(reader.Remaining);
            bool alpha = (format & 0x40000) != 0;
            if (bits == 32) return ReadBgra(data, 0, stride, width, height, topDown: true, alpha, premultiplied: (format & 0x80000) != 0);
            var image = new OfficeRasterImage(width, height);
            byte[] target = image.PixelBuffer;
            for (int y = 0; y < height; y++) {
                for (int x = 0; x < width; x++) {
                    uint color;
                    if (bits == 24) {
                        int from = y * stride + x * 3;
                        color = 0xFF000000 | (uint)(data[from + 2] << 16 | data[from + 1] << 8 | data[from]);
                    } else {
                        int bit = x * bits, index = data[y * stride + bit / 8] >> 8 - bits - bit % 8 & (1 << bits) - 1;
                        color = index < palette.Length ? palette[index] : 0xFF000000;
                    }
                    int to = (y * width + x) * 4;
                    target[to] = (byte)(color >> 16);
                    target[to + 1] = (byte)(color >> 8);
                    target[to + 2] = (byte)color;
                    target[to + 3] = (byte)(color >> 24);
                }
            }
            return image;
        }
    }

    /// <summary>Converts a metafile that another one holds as an image object.</summary>
    private static string? ConvertNested(byte[] data, SvgCanvas canvas, out PictureSize size) {
        size = PictureSize.Default;
        if (canvas.Depth + 1 >= MaximumPictureDepth || !IsMetafile(data)) return null;
        string? picture, omitted;
        try {
            picture = IsEmf(data) ? ConvertEmf(data, canvas.Depth + 1, canvas.Budget, out omitted, out size, canvas.CancellationToken)
                : ConvertWmf(data, canvas.Depth + 1, canvas.Budget, out omitted, out size, canvas.CancellationToken);
        } catch (Exception exception) when (exception is InvalidDataException or OverflowException or ArgumentException or IndexOutOfRangeException) {
            return null;
        }
        if (picture != null && omitted != null) canvas.Omit(omitted);
        return picture;
    }
}
