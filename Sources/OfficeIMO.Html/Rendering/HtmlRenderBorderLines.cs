using OfficeIMO.Drawing;

namespace OfficeIMO.Html;

/// <summary>
/// Grid lines of a long collapsed table, kept as numbers instead of one visual for each line. The table holds all of its
/// lines and every page holds the parts that it shows. Readers that need single lines take them from <see cref="Lines"/>.
/// </summary>
internal sealed class HtmlRenderBorderLines : HtmlRenderVisual {
    private readonly Grid _grid;
    private readonly HtmlRenderOffset[] _offsets;
    // First line and end of every part, in paint order.
    private readonly (int First, int End)[] _parts;

    private HtmlRenderBorderLines(Grid grid, (int First, int End)[] parts, HtmlRenderOffset[] offsets, Bounds bounds, int paintOrder, string? source)
        : base(HtmlRenderVisualKind.Shape, bounds.X, bounds.Y, bounds.Width, bounds.Height, paintOrder, null, source, bounds.LayoutY, bounds.LayoutHeight) {
        _grid = grid;
        _parts = parts;
        _offsets = offsets;
    }

    private HtmlRenderBorderLines(HtmlRenderBorderLines source, double x, double y, double layoutY, HtmlRenderOffset[] offsets, int paintOrder)
        : base(HtmlRenderVisualKind.Shape, x, y, source.Width, source.Height, paintOrder, null, source.Source, layoutY, source.LayoutHeight) {
        _grid = source._grid;
        _parts = source._parts;
        _offsets = offsets;
    }

    /// <summary>Builds the lines in paint order. Every read builds them again.</summary>
    internal IEnumerable<HtmlRenderShape> Lines {
        get {
            foreach ((int first, int end) in _parts) {
                for (int index = first; index < end; index++) yield return Build(index);
            }
        }
    }

    private HtmlRenderShape Build(int index) {
        HtmlRenderShape line = _grid.Build(index, PaintOrder);
        return CopyStackingContextTo(_offsets.Length == 0 ? line : (HtmlRenderShape)line.TranslateThrough(_offsets, PaintOrder));
    }

    /// <summary>
    /// The lines that can paint between <paramref name="start"/> and <paramref name="end"/>. Lines that need no cut stay
    /// together in parts that <paramref name="keep"/> receives; the other lines go to <paramref name="cut"/> one by one.
    /// </summary>
    internal void Slice(double start, double end, Func<HtmlRenderShape, HtmlRenderLineFit> fit,
        Action<HtmlRenderBorderLines> keep, Action<HtmlRenderShape> cut) {
        double moved = 0D;
        foreach (HtmlRenderOffset offset in _offsets) if (!offset.PaintOnly) moved += offset.Y;
        var parts = new List<(int First, int End)>();
        Bounds bounds = default;
        foreach ((int partFirst, int partEnd) in _parts) {
            for (int runStart = partFirst; runStart < partEnd;) {
                int runEnd = Math.Min(partEnd, _grid.RunEnd(runStart));
                // Wider than the slicing tolerance: the caller decides about every line found here.
                (int first, int last) = _grid.Find(runStart, runEnd, start - moved - 0.01D, end - moved + 0.01D);
                for (int index = first; index < last; index++) {
                    HtmlRenderShape line = Build(index);
                    HtmlRenderLineFit result = fit(line);
                    if (result == HtmlRenderLineFit.Outside) continue;
                    if (result == HtmlRenderLineFit.Cut) {
                        Flush();
                        cut(line);
                        continue;
                    }
                    bounds = parts.Count == 0 ? new Bounds(line) : bounds.Include(line);
                    if (parts.Count > 0 && parts[parts.Count - 1].End == index) parts[parts.Count - 1] = (parts[parts.Count - 1].First, index + 1);
                    else parts.Add((index, index + 1));
                }
                runStart = runEnd;
            }
        }
        Flush();

        void Flush() {
            if (parts.Count == 0) return;
            keep(new HtmlRenderBorderLines(_grid, parts.ToArray(), _offsets, bounds, PaintOrder, Source));
            parts.Clear();
        }
    }

    internal override HtmlRenderVisual TranslateCore(double offsetX, double offsetY, int paintOrder) =>
        Move(new[] { new HtmlRenderOffset(offsetX, offsetY, paintOnly: false) }, paintOrder);

    internal override HtmlRenderVisual TranslatePaintCore(double offsetX, double offsetY, int paintOrder) =>
        Move(new[] { new HtmlRenderOffset(offsetX, offsetY, paintOnly: true) }, paintOrder);

    internal override HtmlRenderVisual TranslateThrough(HtmlRenderOffset[] offsets, int paintOrder) =>
        CopyStackingContextTo(Move(offsets, paintOrder));

    private HtmlRenderBorderLines Move(HtmlRenderOffset[] offsets, int paintOrder) {
        double x = X, y = Y, layoutY = LayoutY;
        foreach (HtmlRenderOffset offset in offsets) {
            x += offset.X;
            y += offset.Y;
            if (!offset.PaintOnly) layoutY += offset.Y;
        }
        return new HtmlRenderBorderLines(this, x, y, layoutY, HtmlRenderOffset.Append(_offsets, offsets), paintOrder);
    }

    /// <summary>The visuals with all border lines built, or the same list when it holds none.</summary>
    internal static IReadOnlyList<HtmlRenderVisual> Expand(IReadOnlyList<HtmlRenderVisual> visuals) {
        if (!HtmlRenderVisualLists.Any(visuals, visual => visual is HtmlRenderBorderLines)) return visuals;
        var expanded = new List<HtmlRenderVisual>();
        foreach (HtmlRenderVisual visual in visuals) {
            if (visual is HtmlRenderBorderLines lines) expanded.AddRange(lines.Lines);
            else expanded.Add(visual);
        }
        return expanded;
    }

    private readonly struct Bounds {
        private readonly double _right, _bottom, _layoutBottom;

        internal Bounds(HtmlRenderVisual line) : this(line.X, line.Y, line.LayoutY, line.X + line.Width, line.Y + line.Height, line.LayoutY + line.LayoutHeight) { }

        private Bounds(double x, double y, double layoutY, double right, double bottom, double layoutBottom) {
            X = x;
            Y = y;
            LayoutY = layoutY;
            _right = right;
            _bottom = bottom;
            _layoutBottom = layoutBottom;
        }

        internal double X { get; }
        internal double Y { get; }
        internal double LayoutY { get; }
        internal double Width => _right - X;
        internal double Height => _bottom - Y;
        internal double LayoutHeight => _layoutBottom - LayoutY;

        internal Bounds Include(HtmlRenderVisual line) => new(Math.Min(X, line.X), Math.Min(Y, line.Y), Math.Min(LayoutY, line.LayoutY),
            Math.Max(_right, line.X + line.Width), Math.Max(_bottom, line.Y + line.Height), Math.Max(_layoutBottom, line.LayoutY + line.LayoutHeight));
    }

    /// <summary>Collects the lines of one table in paint order.</summary>
    internal sealed class Grid {
        private const int BlockSize = 1024;
        // Strokes found by comparing them one after another; more different strokes are found through a map.
        private const int MaximumComparedStrokes = 8;
        private readonly List<Line[]> _blocks = new();
        // The horizontal lines, and then the vertical lines of every column boundary, are runs that go down the table.
        private readonly List<int> _runStarts = new();
        private readonly List<Stroke> _strokes = new();
        private Dictionary<Stroke, int>? _strokeNumbers;
        // Row heights are differences of sums, so most of the vertical lines have a length of their own.
        private readonly HtmlRenderShape.CollapsedBorderStrokeShapes _shapes = new(maximumCount: 1024);
        private readonly string _source;
        private int _count;
        private double _horizontalReach;
        private Bounds _bounds;

        internal Grid(string source) => _source = source;

        internal void Add(in HtmlRenderBorderLineSource source, bool horizontal, double x, double y, double length,
            OfficeColor color, double width, OfficeStrokeDashStyle dashStyle, double? boundaryY,
            double before, double after) {
            if (_count == 0 || At(_count - 1) is var previous
                && (previous.Horizontal != horizontal || !horizontal && previous.Boundary != source.Boundary)) _runStarts.Add(_count);
            if (_count % BlockSize == 0) _blocks.Add(new Line[BlockSize]);
            _blocks[_count / BlockSize][_count % BlockSize] = new Line(
                NumberOf(new Stroke(color, width, dashStyle)), length, x, y, horizontal, boundaryY ?? y, source, before, after);
            HtmlRenderShape line = Build(_count, 0);
            _bounds = _count == 0 ? new Bounds(line) : _bounds.Include(line);
            if (horizontal) _horizontalReach = Math.Max(_horizontalReach, Math.Abs(y - (boundaryY ?? y)) + line.LayoutHeight);
            _count++;
        }

        private int NumberOf(Stroke stroke) {
            for (int index = 0; index < _strokes.Count && index < MaximumComparedStrokes; index++) {
                if (_strokes[index].Equals(stroke)) return index;
            }
            if (_strokes.Count >= MaximumComparedStrokes) {
                _strokeNumbers ??= new();
                if (_strokeNumbers.TryGetValue(stroke, out int number)) return number;
                _strokeNumbers.Add(stroke, _strokes.Count);
            }
            _strokes.Add(stroke);
            return _strokes.Count - 1;
        }

        private ref Line At(int index) => ref _blocks[index / BlockSize][index % BlockSize];

        internal HtmlRenderBorderLines? ToVisual(int paintOrder) => _count == 0 ? null
            : new HtmlRenderBorderLines(this, new[] { (0, _count) }, Array.Empty<HtmlRenderOffset>(), _bounds, paintOrder, _source);

        internal HtmlRenderShape Build(int index, int paintOrder) {
            ref Line line = ref At(index);
            Stroke stroke = _strokes[line.StrokeNumber];
            OfficeShape shape = _shapes.Get(line.Horizontal, line.Length + line.Before + line.After, stroke.Color, stroke.Width, stroke.DashStyle);
            return HtmlRenderShape.CreateCollapsedBorderStroke(line.Horizontal, line.X, line.Y, shape, paintOrder,
                new HtmlRenderBorderLineSource(_source, line.Horizontal ? "-h-" : "-v-", line.Boundary, line.Segment, line.Part).ToString(),
                line.BoundaryY, line.Before, line.After);
        }

        internal int RunEnd(int index) {
            int position = _runStarts.BinarySearch(index);
            position = position >= 0 ? position + 1 : ~position;
            return position < _runStarts.Count ? _runStarts[position] : _count;
        }

        /// <summary>The lines of one run that can reach the interval. Rows follow each other, so both ends of the lines are ordered.</summary>
        internal (int First, int End) Find(int runStart, int runEnd, double start, double end) {
            double reach = At(runStart).Horizontal ? _horizontalReach : 0D;
            return (LowerBound(runStart, runEnd, start - reach, bottom: true), LowerBound(runStart, runEnd, end + reach, bottom: false));
        }

        private int LowerBound(int low, int high, double value, bool bottom) {
            while (low < high) {
                int middle = low + ((high - low) >> 1);
                ref Line line = ref At(middle);
                double position = line.Horizontal ? line.BoundaryY : bottom ? line.Y + line.Length : line.Y;
                if (position < value) low = middle + 1;
                else high = middle;
            }
            return low;
        }
    }

    private readonly record struct Stroke(OfficeColor Color, double Width, OfficeStrokeDashStyle DashStyle);

    private readonly struct Line {
        internal Line(int strokeNumber, double length, double x, double y, bool horizontal, double boundaryY, in HtmlRenderBorderLineSource source,
            double before, double after) {
            StrokeNumber = strokeNumber;
            Length = length;
            X = x;
            Y = y;
            Horizontal = horizontal;
            BoundaryY = boundaryY;
            Boundary = source.Boundary;
            Segment = source.Segment;
            Part = source.Stroke;
            Before = (float)before;
            After = (float)after;
        }

        internal double Length { get; }
        internal double X { get; }
        internal double Y { get; }
        internal double BoundaryY { get; }
        internal int StrokeNumber { get; }
        internal int Boundary { get; }
        internal int Segment { get; }
        internal bool Horizontal { get; }
        internal HtmlRenderBorderStroke Part { get; }
        // Half line widths, painted beyond the row at each end.
        internal float Before { get; }
        internal float After { get; }
    }
}

internal enum HtmlRenderLineFit { Outside, Whole, Cut }

/// <summary>A border style can paint one line of the grid as two strokes.</summary>
internal enum HtmlRenderBorderStroke : byte { Single, Outer, Inner }

/// <summary>Names one line of a collapsed table's grid without building the text of its name.</summary>
internal readonly struct HtmlRenderBorderLineSource {
    private readonly string _table;
    private readonly string _direction;

    internal HtmlRenderBorderLineSource(string table, string direction, int boundary, int segment, HtmlRenderBorderStroke stroke = HtmlRenderBorderStroke.Single) {
        _table = table;
        _direction = direction;
        Boundary = boundary;
        Segment = segment;
        Stroke = stroke;
    }

    internal int Boundary { get; }
    internal int Segment { get; }
    internal HtmlRenderBorderStroke Stroke { get; }

    internal HtmlRenderBorderLineSource With(HtmlRenderBorderStroke stroke) => new(_table, _direction, Boundary, Segment, stroke);

    public override string ToString() => string.Concat(_table, _direction, FormattableString.Invariant($"{Boundary}-{Segment}"),
        Stroke == HtmlRenderBorderStroke.Outer ? "-outer" : Stroke == HtmlRenderBorderStroke.Inner ? "-inner" : string.Empty);
}
