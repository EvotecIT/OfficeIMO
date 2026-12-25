namespace OfficeIMO.Drawing;

/// <summary>Reads the outline of a glyph in font units, y up, through a transform.</summary>
internal delegate List<List<OfficePoint>> OfficeGlyphOutlineReader(int glyphId, LayerTransform transform);

/// <summary>Makes vector drawings of COLR v1 glyphs that plain layers cannot represent.</summary>
internal sealed partial class OfficeOpenTypeColorGlyphs {
    // Large enough for a sharp picture where a painter has to rasterize the drawing at its own size.
    internal const double DrawingSize = 256D;
    private const double SweepSampleTurn = 1D / 72D;
    // Path commands, counted once for every nested group that copies them. A mask paints its operand again, so a small
    // graph of nested compositing paints could otherwise grow exponentially.
    private const int MaximumDrawingWork = 4_000_000;

    /// <summary>Whether the drawing of a glyph changes with the text color.</summary>
    internal bool GraphUsesForeground(int glyphId) =>
        _graphs.TryGetValue(glyphId, out PaintNode[]? nodes) && Array.Exists(nodes, UsesForeground);

    private static bool UsesForeground(PaintNode node) =>
        node.Fill is ColorStop fill && fill.UsesForeground
        || node.Gradient != null && Array.Exists(node.Gradient.Stops, stop => stop.Color.UsesForeground)
        || node.Source != null && (Array.Exists(node.Source, UsesForeground) || Array.Exists(node.Backdrop!, UsesForeground));

    // Adding the colors of both operands (plus) has no equivalent in a drawing.
    private static bool IsPaintedCompositeMode(int mode) => mode is >= 0 and <= 11 or >= 13 and <= 27;

    /// <summary>Whether some palette mixes two translucent operands in a way that a drawing can only come close to.</summary>
    private bool MixesTranslucentOperands(int glyphId) => _graphs.TryGetValue(glyphId, out PaintNode[]? nodes)
        && Array.Exists(_palettes, palette => MixesTranslucentOperands(nodes, palette));

    private static bool MixesTranslucentOperands(PaintNode[] nodes, OfficeColor[] palette) => Array.Exists(nodes, node => node.Source != null
        && (node.Mode is >= 9 and <= 11 && !IsOpaque(node.Source, palette, OfficeColor.Black) && !IsOpaque(node.Backdrop!, palette, OfficeColor.Black)
            || MixesTranslucentOperands(node.Source, palette) || MixesTranslucentOperands(node.Backdrop!, palette)));

    private static bool IsOpaque(PaintNode[] nodes, OfficeColor[] palette, OfficeColor foreground) => Array.TrueForAll(nodes, node =>
        node.Source != null ? IsOpaque(node.Source, palette, foreground) && IsOpaque(node.Backdrop!, palette, foreground)
        : node.Fill is ColorStop fill ? fill.Resolve(palette, foreground).A == 255
        : Array.TrueForAll(node.Gradient!.Stops, stop => stop.Color.Resolve(palette, foreground).A == 255));

    // Every filled outline of the graph in paint order. A gradient becomes the mean of its stops, and compositing modes,
    // outer clips and paints that flood the clip box are left out.
    private bool TryFlattenGraph(int glyphId, string? palette, OfficeColor foreground, out IReadOnlyList<OfficeColorGlyphLayer> layers) {
        var flat = new List<OfficeColorGlyphLayer>();
        layers = flat;
        if (!_graphs.TryGetValue(glyphId, out PaintNode[]? nodes)) return false;
        OfficeColor[] colors = _palettes[ResolvePaletteIndex(palette)];
        void Collect(PaintNode[] group) {
            foreach (PaintNode node in group) {
                if (node.Source != null) {
                    Collect(node.Backdrop!);
                    Collect(node.Source);
                } else if (node.Clip is PaintClip clip) {
                    ColorStop[] stops = node.Fill is ColorStop fill ? new[] { fill } : Array.ConvertAll(node.Gradient!.Stops, stop => stop.Color);
                    flat.Add(new OfficeColorGlyphLayer(clip.GlyphId, Mean(stops, colors, foreground), clip.Transform,
                        Array.TrueForAll(stops, stop => stop.UsesForeground)));
                }
            }
        }
        Collect(nodes);
        return flat.Count > 0;
    }

    private static OfficeColor Mean(ColorStop[] stops, OfficeColor[] palette, OfficeColor foreground) {
        double red = 0D, green = 0D, blue = 0D, alpha = 0D;
        foreach (ColorStop stop in stops) {
            OfficeColor color = stop.Resolve(palette, foreground);
            red += color.R * color.A;
            green += color.G * color.A;
            blue += color.B * color.A;
            alpha += color.A;
        }
        return alpha <= 0D ? OfficeColor.Transparent : OfficeColor.FromRgba((byte)Math.Round(red / alpha), (byte)Math.Round(green / alpha),
            (byte)Math.Round(blue / alpha), (byte)Math.Round(alpha / stops.Length));
    }

    /// <summary>Returns the drawing of a paint graph with its box in font units, or null when its extent is unknown.</summary>
    internal OfficeBitmapGlyphImage? CreateDrawing(int glyphId, string? palette, OfficeColor foreground, OfficeGlyphOutlineReader readOutline) {
        if (!_graphs.TryGetValue(glyphId, out PaintNode[]? nodes)) return null;
        var outlines = new Dictionary<PaintClip, List<List<OfficePoint>>>();
        double left = double.PositiveInfinity, bottom = double.PositiveInfinity, right = double.NegativeInfinity, top = double.NegativeInfinity;
        bool floods = false;
        void Include(double x, double y) {
            left = Math.Min(left, x);
            right = Math.Max(right, x);
            bottom = Math.Min(bottom, y);
            top = Math.Max(top, y);
        }
        void Measure(PaintNode[] group) {
            foreach (PaintNode node in group) {
                if (node.Source != null) {
                    Measure(node.Source);
                    Measure(node.Backdrop!);
                    continue;
                }
                floods |= node.Clip == null;
                for (PaintClip? clip = node.Clip; clip != null; clip = clip.Outer) {
                    if (outlines.ContainsKey(clip)) continue;
                    List<List<OfficePoint>> contours = readOutline(clip.GlyphId, clip.Transform);
                    outlines.Add(clip, contours);
                    foreach (List<OfficePoint> contour in contours) foreach (OfficePoint point in contour) Include(point.X, point.Y);
                }
            }
        }
        Measure(nodes);
        // The box of a variable font moves with its axes, which are not read here, so it only bounds paints without another limit.
        bool clips = TryGetClipBox(glyphId, out double boxLeft, out double boxBottom, out double boxRight, out double boxTop, out bool varies)
            && (floods || !varies);
        if (floods && clips) {
            Include(boxLeft, boxBottom);
            Include(boxRight, boxTop);
        }
        // A square box keeps angles, so gradient vectors stay valid in its unit coordinates.
        double side = Math.Max(right - left, top - bottom);
        if (!(side > 0D) || double.IsInfinity(side)) return floods ? null : OfficeBitmapGlyphImage.CreateBlank();
        var painter = new GraphPainter(outlines, _palettes[ResolvePaletteIndex(palette)], foreground, left, bottom, side);
        var drawing = new OfficeDrawing(DrawingSize, DrawingSize);
        painter.Paint(nodes, drawing);
        if (painter.IsApproximated) lock (_approximatedGlyphs) _approximatedGlyphs.Add(glyphId);
        if (clips && (boxLeft > left || boxBottom > bottom || boxRight < (floods ? left + side : right) || boxTop < (floods ? bottom + side : top))) {
            double scale = DrawingSize / side;
            double x0 = Math.Max(0D, (boxLeft - left) * scale), x1 = Math.Min(DrawingSize, (boxRight - left) * scale);
            double y0 = Math.Max(0D, (bottom + side - boxTop) * scale), y1 = Math.Min(DrawingSize, (bottom + side - boxBottom) * scale);
            if (x1 <= x0 || y1 <= y0) return OfficeBitmapGlyphImage.CreateBlank();
            var clipped = new OfficeDrawing(DrawingSize, DrawingSize);
            clipped.AddClippedDrawing(drawing, 0D, 0D, OfficeClipPath.Path(DrawingSize, DrawingSize, new List<OfficePathCommand> {
                OfficePathCommand.MoveTo(x0, y0), OfficePathCommand.LineTo(x1, y0), OfficePathCommand.LineTo(x1, y1), OfficePathCommand.LineTo(x0, y1),
                OfficePathCommand.Close()
            }, OfficeFillRule.NonZero));
            drawing = clipped;
        }
        // An empty drawing is still the artwork of the glyph: it paints nothing, not the base outline.
        return new OfficeBitmapGlyphImage(drawing, left, bottom, side, side);
    }

    private bool TryGetClipBox(int glyphId, out double left, out double bottom, out double right, out double top, out bool varies) {
        left = bottom = right = top = 0D;
        varies = false;
        try {
            if (_reader.ReadUInt32(_colr + 22) == 0) return false;
            int list = Relative32(_reader, _colr, _colr + 22, _colr, _colrEnd, 5);
            uint count = _reader.ReadUInt32(list + 1);
            if (count > MaximumBaseGlyphs) return false;
            EnsureRange(list + 5, checked((int)count * 7), _colr, _colrEnd);
            for (int index = 0; index < (int)count; index++) {
                int record = list + 5 + index * 7;
                if (glyphId < _reader.ReadUInt16(record) || glyphId > _reader.ReadUInt16(record + 2)) continue;
                int box = checked(list + (_reader.Data[record + 4] << 16 | _reader.Data[record + 5] << 8 | _reader.Data[record + 6]));
                EnsureRange(box, 9, _colr, _colrEnd);
                varies = _reader.Data[box] == 2;
                left = _reader.ReadInt16(box + 1);
                bottom = _reader.ReadInt16(box + 3);
                right = _reader.ReadInt16(box + 5);
                top = _reader.ReadInt16(box + 7);
                return right > left && top > bottom;
            }
        } catch (Exception exception) when (exception is InvalidDataException or OverflowException or ArgumentOutOfRangeException or IndexOutOfRangeException) {
            return false;
        }
        return false;
    }

    private sealed class GraphPainter {
        private readonly Dictionary<PaintClip, List<List<OfficePoint>>> _outlines;
        private readonly OfficeColor[] _palette;
        private readonly OfficeColor _foreground;
        // From font units to the unit square of the drawing, y down.
        private readonly OfficeTransform _toUnit;

        internal GraphPainter(Dictionary<PaintClip, List<List<OfficePoint>>> outlines, OfficeColor[] palette, OfficeColor foreground,
            double left, double bottom, double side) {
            _outlines = outlines;
            _palette = palette;
            _foreground = foreground;
            _toUnit = new OfficeTransform(1D / side, 0D, 0D, -1D / side, -left / side, (bottom + side) / side);
        }

        /// <summary>Whether a gradient has more stops than a drawing can hold and became one color.</summary>
        internal bool IsApproximated { get; private set; }

        // While set, colors turn black and keep their alpha, which makes an inverted mask of the shapes.
        private bool _silhouette;
        private int _depth = 1;
        private long _work;

        private void Charge(int commands) {
            _work += (long)(commands + 16) * _depth;
            if (_work > MaximumDrawingWork) throw new InvalidDataException("A COLR v1 glyph exceeds the managed drawing limit.");
        }

        private bool IsOpaque(PaintNode[] nodes) => OfficeOpenTypeColorGlyphs.IsOpaque(nodes, _palette, _foreground);

        private OfficeColor Resolve(ColorStop stop) {
            OfficeColor color = stop.Resolve(_palette, _foreground);
            return _silhouette ? OfficeColor.FromRgba(0, 0, 0, color.A) : color;
        }

        internal void Paint(PaintNode[] nodes, OfficeDrawing target) {
            foreach (PaintNode node in nodes) {
                if (node.Source != null) PaintComposite(node, target);
                else PaintFill(node, target);
            }
        }

        private OfficeDrawing PaintGroup(PaintNode[] nodes) {
            var group = new OfficeDrawing(DrawingSize, DrawingSize);
            _depth++;
            Paint(nodes, group);
            _depth--;
            return group;
        }

        private void PaintComposite(PaintNode node, OfficeDrawing target) {
            Charge(0);
            OfficeDrawing source = PaintGroup(node.Source!), backdrop = PaintGroup(node.Backdrop!);
            // The backdrop of a compositing paint is only its own operand, so the pair is one isolated group.
            var group = new OfficeDrawing(DrawingSize, DrawingSize);
            void Add(OfficeDrawing content, OfficeBlendMode blendMode = OfficeBlendMode.Normal, OfficeDrawing? inside = null) {
                if (content.Elements.Count == 0 || inside != null && inside.Elements.Count == 0) return;
                group.AddEffectDrawing(content, OfficeTransform.Identity, blendMode, inside == null ? null : new OfficeDrawingSoftMask(inside));
            }
            void AddOutside(OfficeDrawing content, PaintNode[] mask) {
                if (content.Elements.Count == 0) return;
                bool silhouette = _silhouette;
                _silhouette = true;
                OfficeDrawing shapes = PaintGroup(mask);
                _silhouette = silhouette;
                group.AddEffectDrawing(content, OfficeTransform.Identity, OfficeBlendMode.Normal,
                    new OfficeDrawingSoftMask(shapes, OfficeSoftMaskMode.Luminosity, backdropColor: OfficeColor.White));
            }
            switch (node.Mode) {
                case 0:
                    return;
                case 1:
                    Add(source);
                    break;
                case 2:
                    Add(backdrop);
                    break;
                case 4:
                    Add(source);
                    Add(backdrop);
                    break;
                case 5:
                    Add(source, inside: backdrop);
                    break;
                case 6:
                    Add(backdrop, inside: source);
                    break;
                // The result of an atop mode has the alpha of one operand. Painting one over the other keeps it while that
                // operand is opaque; two parts that do not overlap keep it while the other one is.
                case 9:
                    if (IsOpaque(node.Backdrop!)) Add(backdrop);
                    else AddOutside(backdrop, node.Source!);
                    Add(source, inside: backdrop);
                    break;
                case 7:
                    AddOutside(source, node.Backdrop!);
                    break;
                case 8:
                    AddOutside(backdrop, node.Source!);
                    break;
                case 10:
                    if (IsOpaque(node.Source!)) Add(source);
                    else AddOutside(source, node.Backdrop!);
                    Add(backdrop, inside: source);
                    break;
                case 11:
                    AddOutside(source, node.Backdrop!);
                    AddOutside(backdrop, node.Source!);
                    break;
                default:
                    Add(backdrop);
                    Add(source, BlendMode(node.Mode));
                    break;
            }
            if (group.Elements.Count > 0) target.AddEffectDrawing(group, OfficeTransform.Identity);
        }

        private static OfficeBlendMode BlendMode(int mode) => mode switch {
            13 => OfficeBlendMode.Screen,
            14 => OfficeBlendMode.Overlay,
            15 => OfficeBlendMode.Darken,
            16 => OfficeBlendMode.Lighten,
            17 => OfficeBlendMode.ColorDodge,
            18 => OfficeBlendMode.ColorBurn,
            19 => OfficeBlendMode.HardLight,
            20 => OfficeBlendMode.SoftLight,
            21 => OfficeBlendMode.Difference,
            22 => OfficeBlendMode.Exclusion,
            23 => OfficeBlendMode.Multiply,
            24 => OfficeBlendMode.Hue,
            25 => OfficeBlendMode.Saturation,
            26 => OfficeBlendMode.Color,
            27 => OfficeBlendMode.Luminosity,
            _ => OfficeBlendMode.Normal
        };

        private void PaintFill(PaintNode node, OfficeDrawing target) {
            List<OfficePathCommand> outline = Outline(node.Clip);
            Charge(outline.Count);
            if (outline.Count == 0 || node.Gradient != null && IsIllFormed(node.Gradient)) return;
            PaintClip? outer = node.Clip?.Outer;
            OfficeDrawing content = outer == null ? target : new OfficeDrawing(DrawingSize, DrawingSize);
            FillOutline(node, outline, content);
            if (outer == null || content.Elements.Count == 0) return;
            for (; outer != null; outer = outer.Outer) {
                List<OfficePathCommand> clip = Outline(outer);
                Charge(clip.Count);
                if (clip.Count == 0) return;
                OfficeDrawing next = outer.Outer == null ? target : new OfficeDrawing(DrawingSize, DrawingSize);
                next.AddClippedDrawing(content, 0D, 0D, OfficeClipPath.Path(DrawingSize, DrawingSize, clip, OfficeFillRule.NonZero));
                content = next;
            }
        }

        // Gradients that the font format says are not rendered.
        private static bool IsIllFormed(PaintGradient gradient) {
            double[] v = gradient.Values;
            bool repeats = gradient.Extend != OfficeGradientSpreadMode.Pad;
            if (repeats && gradient.Stops[0].Offset.Equals(gradient.Stops[gradient.Stops.Length - 1].Offset)) return true;
            return gradient.Kind switch {
                PaintGradientKind.Linear => (v[2] - v[0]) * (v[5] - v[1]) - (v[3] - v[1]) * (v[4] - v[0]) == 0D,
                PaintGradientKind.Radial => v[0] == v[3] && v[1] == v[4] && v[2] == v[5],
                _ => repeats && v[2] == v[3]
            };
        }

        private void FillOutline(PaintNode node, List<OfficePathCommand> outline, OfficeDrawing target) {
            if (node.Gradient is { Kind: PaintGradientKind.Sweep } sweep && ResolveSweep(sweep) is OfficeConicGradient conic) {
                OfficeDrawing regions = conic.CreateDrawing(DrawingSize, DrawingSize);
                Charge(checked((int)OfficeBitmapGlyphImage.CountPathCommands(regions)));
                target.AddClippedDrawing(regions, 0D, 0D, OfficeClipPath.Path(DrawingSize, DrawingSize, outline, OfficeFillRule.NonZero));
                return;
            }
            OfficeShape shape = OfficeShape.Path(DrawingSize, DrawingSize, outline);
            shape.FillRule = OfficeFillRule.NonZero;
            shape.StrokeColor = null;
            shape.FillColor = null;
            if (node.Fill is ColorStop fill) {
                shape.FillColor = Resolve(fill);
            } else if (node.Gradient is PaintGradient gradient) {
                if (gradient.Kind == PaintGradientKind.Linear) shape.FillGradient = ResolveLinear(gradient);
                else if (gradient.Kind == PaintGradientKind.Radial) shape.FillRadialGradient = ResolveRadial(gradient);
                if (shape.FillGradient == null && shape.FillRadialGradient == null)
                    shape.FillColor = Resolve(gradient.Stops[gradient.Stops.Length - 1].Color);
            }
            if (shape.FillColor is { A: 0 }) return;
            target.AddShape(shape, 0D, 0D);
        }

        private List<OfficePathCommand> Outline(PaintClip? clip) {
            var commands = new List<OfficePathCommand>();
            if (clip == null) {
                commands.Add(OfficePathCommand.MoveTo(0D, 0D));
                commands.Add(OfficePathCommand.LineTo(DrawingSize, 0D));
                commands.Add(OfficePathCommand.LineTo(DrawingSize, DrawingSize));
                commands.Add(OfficePathCommand.LineTo(0D, DrawingSize));
                commands.Add(OfficePathCommand.Close());
                return commands;
            }
            foreach (List<OfficePoint> contour in _outlines[clip]) {
                if (contour.Count < 3) continue;
                for (int index = 0; index < contour.Count; index++) {
                    OfficePoint unit = _toUnit.TransformPoint(contour[index]);
                    var point = new OfficePoint(Math.Max(0D, Math.Min(DrawingSize, unit.X * DrawingSize)), Math.Max(0D, Math.Min(DrawingSize, unit.Y * DrawingSize)));
                    commands.Add(index == 0 ? OfficePathCommand.MoveTo(point) : OfficePathCommand.LineTo(point));
                }
                commands.Add(OfficePathCommand.Close());
            }
            return commands;
        }

        private OfficeTransform ToUnit(LayerTransform transform) =>
            new OfficeTransform(transform.Xx, transform.Yx, transform.Xy, transform.Yy, transform.Dx, transform.Dy).Then(_toUnit);

        // Rewrites the stops to run from 0 to 1. When the original ends lie outside, start and end say where the new ones are.
        private List<OfficeGradientStop> UnitStops(PaintGradient gradient, out double start, out double end) {
            GradientStop[] stops = gradient.Stops;
            start = stops[0].Offset;
            end = stops[stops.Length - 1].Offset;
            if (gradient.Extend == OfficeGradientSpreadMode.Pad && start >= 0D && end <= 1D) {
                start = 0D;
                end = 1D;
            }
            double first = start, span = end - start;
            var unit = new List<OfficeGradientStop>(stops.Length + 2);
            foreach (GradientStop stop in stops) {
                double offset = span > 0D ? Math.Max(0D, Math.Min(1D, (stop.Offset - first) / span)) : 0D;
                unit.Add(new OfficeGradientStop(offset, Resolve(stop.Color)));
            }
            if (unit[0].Offset > 0D) unit.Insert(0, new OfficeGradientStop(0D, unit[0].Color));
            if (unit[unit.Count - 1].Offset < 1D || unit.Count == 1) unit.Add(new OfficeGradientStop(1D, unit[unit.Count - 1].Color));
            return unit;
        }

        private OfficeLinearGradient? ResolveLinear(PaintGradient gradient) {
            OfficeTransform toUnit = ToUnit(gradient.Transform);
            double[] v = gradient.Values;
            OfficePoint p0 = toUnit.TransformPoint(new OfficePoint(v[0], v[1]));
            OfficePoint p1 = toUnit.TransformPoint(new OfficePoint(v[2], v[3]));
            OfficePoint p2 = toUnit.TransformPoint(new OfficePoint(v[4], v[5]));
            // Lines of equal color run parallel to p0-p2, so only the part of p0-p1 across them counts.
            double normalX = -(p2.Y - p0.Y), normalY = p2.X - p0.X;
            double normalSquared = normalX * normalX + normalY * normalY;
            if (normalSquared <= 1E-18D) return null;
            double across = ((p1.X - p0.X) * normalX + (p1.Y - p0.Y) * normalY) / normalSquared;
            double dx = normalX * across, dy = normalY * across;
            List<OfficeGradientStop> stops = UnitStops(gradient, out double start, out double end);
            if (end <= start || dx * dx + dy * dy <= 1E-12D) return null;
            // Browsers interpolate alpha apart from the color, and fonts are designed in them.
            OfficeLinearGradient? linear = OfficeLinearGradient.CreateSpread(p0.X + dx * start, p0.Y + dy * start, p0.X + dx * end, p0.Y + dy * end, stops, gradient.Extend,
                OfficeGradientColorInterpolation.Srgb, interpolateAlphaSeparately: true, MaximumGradientStops);
            IsApproximated |= linear == null;
            return linear?.WithSeparateAlphaInterpolation(true);
        }

        private OfficeRadialGradient? ResolveRadial(PaintGradient gradient) {
            double[] v = gradient.Values;
            List<OfficeGradientStop> stops = UnitStops(gradient, out double start, out double end);
            if (end <= start) return null;
            double dx = v[3] - v[0], dy = v[4] - v[1], dr = v[5] - v[2];
            // Moving the ends outward can reach negative radii, which paint nothing.
            double startRadius = v[2] + dr * start, endRadius = v[2] + dr * end;
            if ((startRadius < 0D || endRadius < 0D) && gradient.Extend != OfficeGradientSpreadMode.Pad) {
                // A repeating gradient keeps its period, so its ends move by whole periods instead of being cut at radius zero.
                double period = end - start;
                double cycles = Math.Ceiling(-Math.Min(startRadius, endRadius) / (Math.Abs(dr) * period)) * Math.Sign(dr);
                start += cycles * period;
                end += cycles * period;
                startRadius = Math.Max(0D, v[2] + dr * start);
                endRadius = Math.Max(0D, v[2] + dr * end);
                if (gradient.Extend == OfficeGradientSpreadMode.Reflect && cycles % 2D != 0D)
                    stops = stops.AsEnumerable().Reverse().Select(stop => new OfficeGradientStop(1D - stop.Offset, stop.Color)).ToList();
            } else if (startRadius < 0D || endRadius < 0D) {
                double zero = -v[2] / dr;
                List<OfficeExpandedGradientStop>? cut = OfficeGradientSpread.Expand(stops, OfficeGradientSpreadMode.Pad,
                    startRadius < 0D ? (zero - start) / (end - start) : 0D, endRadius < 0D ? (zero - start) / (end - start) : 1D,
                    OfficeGradientColorInterpolation.Srgb, interpolateAlphaSeparately: true, MaximumGradientStops);
                if (cut == null) {
                    IsApproximated = true;
                    return null;
                }
                double from = cut[0].Position, length = cut[cut.Count - 1].Position - from;
                if (length <= 0D) return null;
                stops = cut.ConvertAll(stop => new OfficeGradientStop((stop.Position - from) / length, stop.Color));
                if (startRadius < 0D) start = zero;
                else end = zero;
                startRadius = Math.Max(0D, v[2] + dr * start);
                endRadius = Math.Max(0D, v[2] + dr * end);
            }
            if (dx == 0D && dy == 0D && startRadius.Equals(endRadius)) return null;
            OfficeTransform toUnit = ToUnit(gradient.Transform);
            if (!toUnit.TryInvert(out _)) return null;
            return new OfficeRadialGradient(v[0] + dx * start, v[1] + dy * start, startRadius, v[0] + dx * end, v[1] + dy * end, endRadius, stops)
                .TransformCoordinates(toUnit)
                .WithSpreadMode(gradient.Extend)
                .WithSeparateAlphaInterpolation(true);
        }

        // An affine transform maps rays to rays, so a transformed sweep is still a function of the angle around its center.
        private OfficeConicGradient? ResolveSweep(PaintGradient gradient) {
            double[] v = gradient.Values;
            double startTurn = v[2], endTurn = v[3];
            List<OfficeGradientStop> stops = UnitStops(gradient, out double start, out double end);
            if (end <= start) return null;
            double sweep = endTurn - startTurn;
            endTurn = startTurn + sweep * end;
            startTurn += sweep * start;
            if (startTurn > endTurn) {
                (startTurn, endTurn) = (endTurn, startTurn);
                stops = stops.AsEnumerable().Reverse().Select(stop => new OfficeGradientStop(1D - stop.Offset, stop.Color)).ToList();
            }
            double length = Math.Max(endTurn - startTurn, 1E-6D);
            List<OfficeExpandedGradientStop>? turn = OfficeGradientSpread.Expand(stops, gradient.Extend, -startTurn / length, (1D - startTurn) / length,
                OfficeGradientColorInterpolation.Srgb, interpolateAlphaSeparately: true, MaximumGradientStops);
            OfficeTransform toUnit = ToUnit(gradient.Transform);
            double determinant = toUnit.M11 * toUnit.M22 - toUnit.M12 * toUnit.M21;
            IsApproximated |= turn == null;
            if (turn == null || Math.Abs(determinant) <= 1E-18D) return null;

            // Clockwise turns from straight up, as the drawing counts them, for a counter-clockwise turn from the x axis of the font.
            double Direction(double fontTurn) {
                double angle = fontTurn * 2D * Math.PI, x = Math.Cos(angle), y = Math.Sin(angle);
                return Math.Atan2(toUnit.M12 * x + toUnit.M22 * y, toUnit.M11 * x + toUnit.M21 * y) / (2D * Math.PI) + 0.25D;
            }
            double origin = Direction(0D), previous = 0D;
            var rays = new List<OfficeGradientStop>();
            void AddRay(double fontTurn, OfficeColor color) {
                double offset = determinant > 0D ? Direction(fontTurn) - origin : origin - Direction(fontTurn);
                offset -= Math.Floor(offset + 1E-9D);
                // The last ray is the first one again.
                if (fontTurn >= 1D - 1E-9D) offset = 1D;
                previous = Math.Max(previous, Math.Min(1D, Math.Max(0D, offset)));
                rays.Add(new OfficeGradientStop(previous, color));
            }
            for (int index = 0; index < turn.Count; index++) {
                double fontTurn = startTurn + turn[index].Position * length;
                if (index > 0) {
                    double before = startTurn + turn[index - 1].Position * length;
                    int samples = (int)Math.Floor((fontTurn - before) / SweepSampleTurn);
                    for (int sample = 1; sample <= samples; sample++) {
                        double ratio = sample / (samples + 1D);
                        AddRay(before + (fontTurn - before) * ratio, OfficeGradientColors.Interpolate(turn[index - 1].Color, turn[index].Color, ratio,
                            OfficeGradientColorInterpolation.Srgb, interpolateAlphaSeparately: true));
                    }
                }
                AddRay(fontTurn, turn[index].Color);
            }
            if (determinant < 0D) rays = rays.AsEnumerable().Reverse().Select(ray => new OfficeGradientStop(1D - ray.Offset, ray.Color)).ToList();
            OfficePoint center = toUnit.TransformPoint(new OfficePoint(v[0], v[1]));
            return new OfficeConicGradient(center.X, center.Y, origin * 360D, rays);
        }
    }
}
