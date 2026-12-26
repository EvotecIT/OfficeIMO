namespace OfficeIMO.Drawing;

/// <summary>
/// Reads COLR v1 paint graphs. A glyph of plain filled outlines becomes the painter's-order layers of COLR v0;
/// one with gradients, nested clips or compositing keeps its nodes, from which a vector drawing is made.
/// </summary>
internal sealed partial class OfficeOpenTypeColorGlyphs {
    private const int MaximumPaintDepth = 64;
    private const int MaximumFlattenedLayersPerGlyph = 4096;
    private const int MaximumGradientStops = 1024;
    private const int CompositeModeSourceOver = 3;

    private sealed class PaintGraph {
        private readonly OfficeOpenTypeReader _reader;
        private readonly int _colr, _colrEnd, _layerList, _layerCount;
        private readonly Dictionary<int, int> _basePaints;
        // Whether the instance lies off the default coordinates, where the deltas of variable paints, which are not read, change values.
        private readonly bool _varies;
        private int _nodeCount;
        private bool _approximated;

        private PaintGraph(OfficeOpenTypeReader reader, int colr, int colrEnd, int layerList, int layerCount, Dictionary<int, int> basePaints, bool varies) {
            _varies = varies;
            _reader = reader;
            _colr = colr;
            _colrEnd = colrEnd;
            _layerList = layerList;
            _layerCount = layerCount;
            _basePaints = basePaints;
        }

        internal static void Flatten(
            OfficeOpenTypeReader reader,
            int colr,
            int colrEnd,
            Dictionary<int, LayerRecord[]> layerMap,
            Dictionary<int, PaintNode[]> graphMap,
            HashSet<int> approximatedGlyphs,
            bool varies) {
            EnsureRange(colr, 34, colr, colrEnd);
            uint baseListOffset = reader.ReadUInt32(colr + 14);
            uint layerListOffset = reader.ReadUInt32(colr + 18);
            if (baseListOffset == 0) return;
            int baseList = Relative32(reader, colr, colr + 14, colr, colrEnd, 4);
            int layerList = layerListOffset == 0 ? 0 : Relative32(reader, colr, colr + 18, colr, colrEnd, 4);
            int layerCount = layerList == 0 ? 0 : CheckedCount(reader.ReadUInt32(layerList));
            if (layerList != 0) EnsureRange(layerList + 4, checked(layerCount * 4), colr, colrEnd);
            int baseCount = CheckedCount(reader.ReadUInt32(baseList));
            EnsureRange(baseList + 4, checked(baseCount * 6), colr, colrEnd);

            var basePaints = new Dictionary<int, int>(baseCount);
            for (int index = 0; index < baseCount; index++) {
                int record = baseList + 4 + index * 6;
                basePaints[reader.ReadUInt16(record)] = Relative32(reader, baseList, record + 2, colr, colrEnd, 1);
            }

            foreach (KeyValuePair<int, int> basePaint in basePaints) {
                var graph = new PaintGraph(reader, colr, colrEnd, layerList, layerCount, basePaints, varies);
                var nodes = new List<PaintNode>();
                graph.Walk(basePaint.Value, LayerTransform.Identity, null, nodes, 0);
                if (nodes.Count == 0) continue;
                if (nodes.TrueForAll(node => node.Fill is ColorStop && node.Clip is { Outer: null })) {
                    layerMap[basePaint.Key] = nodes.ConvertAll(node =>
                        new LayerRecord(node.Clip!.GlyphId, node.Fill!.Value, node.Clip.Transform)).ToArray();
                } else {
                    layerMap.Remove(basePaint.Key);
                    graphMap[basePaint.Key] = nodes.ToArray();
                }
                if (graph._approximated) approximatedGlyphs.Add(basePaint.Key);
            }
        }

        private static int CheckedCount(uint count) =>
            count > MaximumExpandedLayers ? throw new InvalidDataException("The COLR v1 lists exceed the managed color-glyph limits.") : (int)count;

        private void Walk(int paint, LayerTransform transform, PaintClip? clip, List<PaintNode> nodes, int depth) {
            if (depth > MaximumPaintDepth) throw new InvalidDataException("The COLR v1 paint graph is too deep or cyclic.");
            EnsureRange(paint, 1, _colr, _colrEnd);
            int next = depth + 1;
            int format = _reader.Data[paint];
            // Odd formats from 3 to 9 and from 13 to 31 are the variable twins of the format before them.
            if (_varies && format % 2 == 1 && format is (>= 3 and <= 9) or (>= 13 and <= 31)) _approximated = true;
            switch (format) {
                case 1: {
                    EnsureRange(paint, 6, _colr, _colrEnd);
                    int count = _reader.Data[paint + 1];
                    uint first = _reader.ReadUInt32(paint + 2);
                    if (first > (uint)_layerCount || count > _layerCount - (int)first) throw new InvalidDataException("A COLR v1 layer range is invalid.");
                    for (int index = 0; index < count; index++) {
                        int entry = _layerList + 4 + ((int)first + index) * 4;
                        Walk(Relative32(_reader, _layerList, entry, _colr, _colrEnd, 1), transform, clip, nodes, next);
                    }
                    return;
                }
                case 2:
                case 3:
                    EnsureRange(paint, 5, _colr, _colrEnd);
                    Add(nodes, new PaintNode(clip, new ColorStop(_reader.ReadUInt16(paint + 1), _reader.ReadF2Dot14(paint + 3))));
                    return;
                case 4:
                case 5:
                case 6:
                case 7:
                case 8:
                case 9:
                    if (ReadGradient(paint, format - format % 2, variable: format % 2 == 1, transform) is PaintGradient gradient)
                        Add(nodes, new PaintNode(clip, gradient));
                    return;
                case 10:
                    EnsureRange(paint, 6, _colr, _colrEnd);
                    int clipGlyph = _reader.ReadUInt16(paint + 4);
                    if (clipGlyph >= _reader.GlyphCount) throw new InvalidDataException("A COLR v1 paint references an invalid glyph.");
                    Walk(Child(paint), transform, new PaintClip(clipGlyph, transform, clip), nodes, next);
                    return;
                case 11:
                    EnsureRange(paint, 3, _colr, _colrEnd);
                    if (_basePaints.TryGetValue(_reader.ReadUInt16(paint + 1), out int colrGlyph)) {
                        Walk(colrGlyph, transform, clip, nodes, next);
                    }
                    return;
                case 32: {
                    EnsureRange(paint, 8, _colr, _colrEnd);
                    int mode = _reader.Data[paint + 4];
                    int source = ReadOffset24(paint, paint + 1), backdrop = ReadOffset24(paint, paint + 5);
                    if (mode == CompositeModeSourceOver) {
                        Walk(backdrop, transform, clip, nodes, next);
                        Walk(source, transform, clip, nodes, next);
                        return;
                    }
                    var sourceNodes = new List<PaintNode>();
                    var backdropNodes = new List<PaintNode>();
                    Walk(source, transform, clip, sourceNodes, next);
                    Walk(backdrop, transform, clip, backdropNodes, next);
                    if (!IsPaintedCompositeMode(mode)) _approximated = true;
                    Add(nodes, new PaintNode(mode, sourceNodes.ToArray(), backdropNodes.ToArray()));
                    return;
                }
                default:
                    if (format < 12 || format > 31) {
                        _approximated = true;
                        return;
                    }
                    Walk(Child(paint), transform.Then(ReadTransform(paint, format)), clip, nodes, next);
                    return;
            }
        }

        // Each variable format shares the prefix of its static format, so the default instance reads the same.
        private LayerTransform ReadTransform(int paint, int format) {
            int staticFormat = format % 2 == 1 ? format - 1 : format;
            int field = paint + 4;
            double Fixed(int offset) => _reader.ReadInt32(offset) / 65536D;
            double Word(int offset) {
                EnsureRange(offset, 2, _colr, _colrEnd);
                return _reader.ReadInt16(offset);
            }
            double Angle(int offset) {
                EnsureRange(offset, 2, _colr, _colrEnd);
                return _reader.ReadF2Dot14(offset) * Math.PI;
            }
            double Scale(int offset) {
                EnsureRange(offset, 2, _colr, _colrEnd);
                return _reader.ReadF2Dot14(offset);
            }
            switch (staticFormat) {
                case 12: {
                    int affine = ReadOffset24(paint, paint + 4);
                    EnsureRange(affine, 24, _colr, _colrEnd);
                    return new LayerTransform(Fixed(affine), Fixed(affine + 8), Fixed(affine + 4), Fixed(affine + 12), Fixed(affine + 16), Fixed(affine + 20));
                }
                case 14:
                    return LayerTransform.Translation(Word(field), Word(field + 2));
                case 16:
                    return new LayerTransform(Scale(field), 0D, 0D, Scale(field + 2), 0D, 0D);
                case 18:
                    return new LayerTransform(Scale(field), 0D, 0D, Scale(field + 2), 0D, 0D).AroundCenter(Word(field + 4), Word(field + 6));
                case 20:
                    return new LayerTransform(Scale(field), 0D, 0D, Scale(field), 0D, 0D);
                case 22:
                    return new LayerTransform(Scale(field), 0D, 0D, Scale(field), 0D, 0D).AroundCenter(Word(field + 2), Word(field + 4));
                case 24:
                    return LayerTransform.Rotation(Angle(field));
                case 26:
                    return LayerTransform.Rotation(Angle(field)).AroundCenter(Word(field + 2), Word(field + 4));
                case 28:
                    return new LayerTransform(1D, Math.Tan(Angle(field)), Math.Tan(Angle(field + 2)), 1D, 0D, 0D);
                default:
                    return new LayerTransform(1D, Math.Tan(Angle(field)), Math.Tan(Angle(field + 2)), 1D, 0D, 0D)
                        .AroundCenter(Word(field + 4), Word(field + 6));
            }
        }

        private void Add(List<PaintNode> nodes, PaintNode node) {
            if (++_nodeCount > MaximumFlattenedLayersPerGlyph) throw new InvalidDataException("A COLR v1 glyph exceeds the managed layer limit.");
            nodes.Add(node);
        }

        // Linear: p0, p1, p2. Radial: c0, r0, c1, r1. Sweep: center, start and end angle in counter-clockwise turns.
        private PaintGradient? ReadGradient(int paint, int format, bool variable, LayerTransform transform) {
            int count = format == 8 ? 4 : 6;
            EnsureRange(paint + 4, count * 2, _colr, _colrEnd);
            var values = new double[count];
            for (int index = 0; index < count; index++) {
                int offset = paint + 4 + index * 2;
                values[index] = format == 8 && index >= 2 ? (_reader.ReadF2Dot14(offset) + 1D) / 2D
                    : format == 6 && (index == 2 || index == 5) ? _reader.ReadUInt16(offset) : _reader.ReadInt16(offset);
            }

            int colorLine = Child(paint);
            EnsureRange(colorLine, 3, _colr, _colrEnd);
            int stopCount = _reader.ReadUInt16(colorLine + 1);
            int stride = variable ? 10 : 6;
            EnsureRange(colorLine + 3, checked(stopCount * stride), _colr, _colrEnd);
            if (stopCount == 0) return null;
            if (stopCount > MaximumGradientStops) throw new InvalidDataException("A COLR v1 gradient exceeds the managed stop limit.");
            var stops = new GradientStop[stopCount];
            for (int index = 0; index < stopCount; index++) {
                int stop = colorLine + 3 + index * stride;
                stops[index] = new GradientStop(_reader.ReadF2Dot14(stop), new ColorStop(_reader.ReadUInt16(stop + 2), _reader.ReadF2Dot14(stop + 4)));
            }
            OfficeGradientSpreadMode extend = _reader.Data[colorLine] == 1 ? OfficeGradientSpreadMode.Repeat
                : _reader.Data[colorLine] == 2 ? OfficeGradientSpreadMode.Reflect : OfficeGradientSpreadMode.Pad;
            return new PaintGradient((PaintGradientKind)format, values, stops.OrderBy(stop => stop.Offset).ToArray(), extend, transform);
        }

        private int Child(int paint) => ReadOffset24(paint, paint + 1);

        private int ReadOffset24(int origin, int location) {
            EnsureRange(location, 3, _colr, _colrEnd);
            byte[] data = _reader.Data;
            int offset = origin + (data[location] << 16 | data[location + 1] << 8 | data[location + 2]);
            EnsureRange(offset, 1, _colr, _colrEnd);
            return offset;
        }
    }

    private enum PaintGradientKind { Linear = 4, Radial = 6, Sweep = 8 }

    private sealed class PaintGradient {
        internal PaintGradient(PaintGradientKind kind, double[] values, GradientStop[] stops, OfficeGradientSpreadMode extend, LayerTransform transform) {
            Kind = kind;
            Values = values;
            Stops = stops;
            Extend = extend;
            Transform = transform;
        }

        internal PaintGradientKind Kind { get; }
        internal double[] Values { get; }
        /// <summary>At least one stop, ordered by offset. Offsets can lie outside 0 to 1.</summary>
        internal GradientStop[] Stops { get; }
        internal OfficeGradientSpreadMode Extend { get; }
        /// <summary>From the coordinates of the gradient to font units.</summary>
        internal LayerTransform Transform { get; }
    }

    private readonly struct GradientStop {
        internal GradientStop(double offset, ColorStop color) {
            Offset = offset;
            Color = color;
        }

        internal double Offset { get; }
        internal ColorStop Color { get; }
    }

    /// <summary>The glyph outline that a paint fills, inside the outlines of any enclosing glyph paints.</summary>
    private sealed class PaintClip {
        internal PaintClip(int glyphId, LayerTransform transform, PaintClip? outer) {
            GlyphId = glyphId;
            Transform = transform;
            Outer = outer;
        }

        internal int GlyphId { get; }
        internal LayerTransform Transform { get; }
        internal PaintClip? Outer { get; }
    }

    /// <summary>A solid or gradient fill, or two groups of nodes combined by a compositing mode.</summary>
    private sealed class PaintNode {
        internal PaintNode(PaintClip? clip, ColorStop fill) {
            Clip = clip;
            Fill = fill;
        }

        internal PaintNode(PaintClip? clip, PaintGradient gradient) {
            Clip = clip;
            Gradient = gradient;
        }

        internal PaintNode(int mode, PaintNode[] source, PaintNode[] backdrop) {
            Mode = mode;
            Source = source;
            Backdrop = backdrop;
        }

        /// <summary>Null when the paint floods the clip box of the color glyph.</summary>
        internal PaintClip? Clip { get; }
        internal ColorStop? Fill { get; }
        internal PaintGradient? Gradient { get; }
        internal int Mode { get; }
        internal PaintNode[]? Source { get; }
        internal PaintNode[]? Backdrop { get; }
    }

    private readonly struct ColorStop {
        internal ColorStop(int paletteEntry, double alpha) {
            PaletteEntry = paletteEntry;
            Alpha = alpha;
        }

        internal int PaletteEntry { get; }
        internal double Alpha { get; }
        internal bool UsesForeground => PaletteEntry == ushort.MaxValue;

        internal OfficeColor Resolve(OfficeColor[] palette, OfficeColor foreground) {
            OfficeColor color = !UsesForeground && PaletteEntry < palette.Length ? palette[PaletteEntry] : foreground;
            if (Alpha == 1D) return color;
            return OfficeColor.FromRgba(color.R, color.G, color.B, (byte)Math.Round(color.A * Math.Max(0D, Math.Min(1D, Alpha))));
        }
    }
}

/// <summary>Affine transform in font units, using the OpenType x' = xx·x + xy·y + dx convention.</summary>
internal readonly struct LayerTransform {
    internal static readonly LayerTransform Identity = new(1D, 0D, 0D, 1D, 0D, 0D);

    internal LayerTransform(double xx, double xy, double yx, double yy, double dx, double dy) {
        Xx = xx;
        Xy = xy;
        Yx = yx;
        Yy = yy;
        Dx = dx;
        Dy = dy;
    }

    internal double Xx { get; }
    internal double Xy { get; }
    internal double Yx { get; }
    internal double Yy { get; }
    internal double Dx { get; }
    internal double Dy { get; }

    internal static LayerTransform Translation(double dx, double dy) => new(1D, 0D, 0D, 1D, dx, dy);

    internal static LayerTransform Rotation(double angle) {
        double cos = Math.Cos(angle), sin = Math.Sin(angle);
        return new LayerTransform(cos, -sin, sin, cos, 0D, 0D);
    }

    internal LayerTransform AroundCenter(double x, double y) => Translation(x, y).Then(this).Then(Translation(-x, -y));

    /// <summary>Returns this transform applied after <paramref name="inner"/>, as a nested paint requires.</summary>
    internal LayerTransform Then(LayerTransform inner) => new(
        Xx * inner.Xx + Xy * inner.Yx,
        Xx * inner.Xy + Xy * inner.Yy,
        Yx * inner.Xx + Yy * inner.Yx,
        Yx * inner.Xy + Yy * inner.Yy,
        Dx + Xx * inner.Dx + Xy * inner.Dy,
        Dy + Yx * inner.Dx + Yy * inner.Dy);
}
