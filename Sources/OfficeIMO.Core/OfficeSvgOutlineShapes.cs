using System.Globalization;
using System.Text;

namespace OfficeIMO.Drawing;

/// <summary>
/// Writes the outlines of text as references to shapes that the SVG defines once, for documents with much text.
/// Letters are told apart by the space between them, so the result looks the same as one path for the whole text.
/// </summary>
internal sealed class OfficeSvgOutlineShapes {
    private const double Precision = 1000D;
    private readonly string _idPrefix;
    private readonly Dictionary<ulong, List<Shape>> _shapes = new();
    private readonly StringBuilder _definitions = new();
    private readonly List<long> _current = new();
    private int _count;

    /// <param name="idPrefix">Start of the shape ids, unique in the document that will hold the SVG.</param>
    internal OfficeSvgOutlineShapes(string idPrefix) => _idPrefix = idPrefix;

    /// <summary>Writes the shapes that the appended references use. It belongs anywhere in the same document.</summary>
    internal void AppendDefinitions(StringBuilder output) {
        if (_count > 0) output.Append("<defs>").Append(_definitions).Append("</defs>");
    }

    /// <summary>Fills <paramref name="contours"/>, in canvas units, with <paramref name="color"/>.</summary>
    internal void AppendFill(StringBuilder output, IReadOnlyList<List<OfficePoint>> contours, double scale, OfficeColor color, CancellationToken token) {
        Contour[] sorted = SortAlongText(contours);
        if (sorted.Length == 0) return;
        output.Append("<g").AppendPaintAttribute("fill", color).Append('>');
        for (int start = 0; start < sorted.Length;) {
            token.ThrowIfCancellationRequested();
            // Contours that share a stretch of the line can belong to one letter, such as a bowl and its hole.
            double end = sorted[start].End;
            int next = start + 1;
            for (; next < sorted.Length && sorted[next].Start <= end; next++) end = Math.Max(end, sorted[next].End);
            // In source order, so that a letter gives the same shape wherever it stands.
            Array.Sort(sorted, start, next - start, SourceOrder.Instance);
            AppendReference(output, contours, sorted, start, next, scale);
            start = next;
        }
        output.Append("</g>");
    }

    private void AppendReference(StringBuilder output, IReadOnlyList<List<OfficePoint>> contours, Contour[] sorted, int start, int end, double scale) {
        OfficePoint origin = contours[sorted[start].Index][0];
        _current.Clear();
        for (int index = start; index < end; index++) {
            List<OfficePoint> contour = contours[sorted[index].Index];
            _current.Add(contour.Count);
            foreach (OfficePoint point in contour) {
                _current.Add((long)Math.Round((point.X - origin.X) / scale * Precision));
                _current.Add((long)Math.Round((point.Y - origin.Y) / scale * Precision));
            }
        }
        output.Append("<use href=\"#").Append(_idPrefix).Append(Resolve().ToString(CultureInfo.InvariantCulture))
            .Append("\" x=\"").AppendNumber(origin.X / scale).Append("\" y=\"").AppendNumber(origin.Y / scale).Append("\"/>");
    }

    private int Resolve() {
        ulong hash = 14695981039346656037UL;
        foreach (long value in _current) hash = unchecked((hash ^ (ulong)value) * 1099511628211UL);
        if (!_shapes.TryGetValue(hash, out List<Shape>? candidates)) _shapes.Add(hash, candidates = new List<Shape>(1));
        foreach (Shape candidate in candidates)
            if (candidate.Matches(_current)) return candidate.Id;
        var shape = new Shape(++_count, _current.ToArray());
        candidates.Add(shape);
        AppendDefinition(shape);
        return shape.Id;
    }

    private void AppendDefinition(Shape shape) {
        _definitions.Append("<path id=\"").Append(_idPrefix).Append(shape.Id.ToString(CultureInfo.InvariantCulture)).Append("\" d=\"");
        for (int position = 0; position < shape.Values.Length;) {
            long points = shape.Values[position++];
            for (long point = 0; point < points; point++) {
                _definitions.Append(point == 0 ? 'M' : 'L').AppendNumber(shape.Values[position++] / Precision)
                    .Append(' ').AppendNumber(shape.Values[position++] / Precision);
            }
            _definitions.Append('Z');
        }
        _definitions.Append("\"/>");
    }

    // Measures the contours along the longer side of the text and sorts them by where they start there.
    private static Contour[] SortAlongText(IReadOnlyList<List<OfficePoint>> contours) {
        var horizontal = new List<Contour>(contours.Count);
        var vertical = new List<Contour>(contours.Count);
        double minX = double.PositiveInfinity, maxX = double.NegativeInfinity, minY = double.PositiveInfinity, maxY = double.NegativeInfinity;
        for (int index = 0; index < contours.Count; index++) {
            if (contours[index].Count < 3) continue;
            double left = double.PositiveInfinity, right = double.NegativeInfinity, top = double.PositiveInfinity, bottom = double.NegativeInfinity;
            foreach (OfficePoint point in contours[index]) {
                left = Math.Min(left, point.X);
                right = Math.Max(right, point.X);
                top = Math.Min(top, point.Y);
                bottom = Math.Max(bottom, point.Y);
            }
            horizontal.Add(new Contour(index, left, right));
            vertical.Add(new Contour(index, top, bottom));
            minX = Math.Min(minX, left);
            maxX = Math.Max(maxX, right);
            minY = Math.Min(minY, top);
            maxY = Math.Max(maxY, bottom);
        }
        Contour[] sorted = (maxX - minX >= maxY - minY ? horizontal : vertical).ToArray();
        Array.Sort(sorted, TextOrder.Instance);
        return sorted;
    }

    private readonly struct Contour {
        internal Contour(int index, double start, double end) {
            Index = index;
            Start = start;
            End = end;
        }
        internal int Index { get; }
        internal double Start { get; }
        internal double End { get; }
    }

    private sealed class TextOrder : IComparer<Contour> {
        internal static readonly TextOrder Instance = new();
        public int Compare(Contour x, Contour y) => x.Start.CompareTo(y.Start);
    }

    private sealed class SourceOrder : IComparer<Contour> {
        internal static readonly SourceOrder Instance = new();
        public int Compare(Contour x, Contour y) => x.Index.CompareTo(y.Index);
    }

    private sealed class Shape {
        internal Shape(int id, long[] values) {
            Id = id;
            Values = values;
        }
        internal int Id { get; }
        internal long[] Values { get; }
        internal bool Matches(List<long> values) {
            if (values.Count != Values.Length) return false;
            for (int index = 0; index < Values.Length; index++)
                if (values[index] != Values[index]) return false;
            return true;
        }
    }
}
