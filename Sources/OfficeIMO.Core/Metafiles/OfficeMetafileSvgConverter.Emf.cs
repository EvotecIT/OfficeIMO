using System.Text;
using System.Threading;

namespace OfficeIMO.Drawing;

internal static partial class OfficeMetafileSvgConverter {
    private static string? ConvertEmf(byte[] data, int depth, WorkBudget? budget, out string? omitted, out PictureSize size, CancellationToken cancellationToken) {
        omitted = null;
        size = PictureSize.Default;
        int boundsLeft = ReadInt32(data, 8), boundsTop = ReadInt32(data, 12), boundsRight = ReadInt32(data, 16), boundsBottom = ReadInt32(data, 20);
        int frameLeft = ReadInt32(data, 24), frameTop = ReadInt32(data, 28), frameRight = ReadInt32(data, 32), frameBottom = ReadInt32(data, 36);
        int deviceWidth = ReadInt32(data, 72), deviceHeight = ReadInt32(data, 76);
        int millimetersWidth = ReadInt32(data, 80), millimetersHeight = ReadInt32(data, 84);
        double pixelsPerMillimeterX = deviceWidth > 0 && millimetersWidth > 0 ? deviceWidth / (double)millimetersWidth : 96D / 25.4D;
        double pixelsPerMillimeterY = deviceHeight > 0 && millimetersHeight > 0 ? deviceHeight / (double)millimetersHeight : 96D / 25.4D;
        int headerSize = ReadInt32(data, 4);
        // The micrometer device size refines the millimeter size when the header carries it.
        // Some headers claim it but hold other data there, so it has to agree with the millimeters.
        if (headerSize >= 108) {
            int micrometersWidth = ReadInt32(data, 100), micrometersHeight = ReadInt32(data, 104);
            if (deviceWidth > 0 && Math.Abs(micrometersWidth / 1000D - millimetersWidth) <= 1D && micrometersWidth > 0) pixelsPerMillimeterX = deviceWidth * 1000D / micrometersWidth;
            if (deviceHeight > 0 && Math.Abs(micrometersHeight / 1000D - millimetersHeight) <= 1D && micrometersHeight > 0) pixelsPerMillimeterY = deviceHeight * 1000D / micrometersHeight;
        }

        double viewLeft, viewTop, viewWidth, viewHeight;
        bool framed = frameRight > frameLeft && frameBottom > frameTop;
        if (framed) {
            viewLeft = frameLeft / 100D * pixelsPerMillimeterX;
            viewTop = frameTop / 100D * pixelsPerMillimeterY;
            viewWidth = ((double)frameRight - frameLeft) / 100D * pixelsPerMillimeterX;
            viewHeight = ((double)frameBottom - frameTop) / 100D * pixelsPerMillimeterY;
        } else if (boundsRight >= boundsLeft && boundsBottom >= boundsTop) {
            viewLeft = boundsLeft;
            viewTop = boundsTop;
            viewWidth = (double)boundsRight - boundsLeft + 1;
            viewHeight = (double)boundsBottom - boundsTop + 1;
        } else {
            return null;
        }
        double widthPoints = framed ? ((double)frameRight - frameLeft) / 2540D * 72D : viewWidth * 0.75D;
        double heightPoints = framed ? ((double)frameBottom - frameTop) / 2540D * 72D : viewHeight * 0.75D;

        // The EMF+ records carry transparency and gradients that their EMF fallback can only approximate, but the
        // fallback is the better picture when some EMF+ record is not drawn.
        SvgCanvas? drawn = null;
        if (TryFindEmfPlus(data, out bool hasFallback)) {
            drawn = Play(plus: true);
            if (!drawn.HasContent) drawn = null;
        }
        if (drawn == null || drawn.Omitted != null && hasFallback) {
            SvgCanvas fallback = Play(plus: false);
            omitted = fallback.Omitted;
            // Some files mark records as a complete copy that hold little more than the text.
            if (fallback.HasContent && (drawn == null || fallback.Omitted == null && fallback.ShapeCount * 2L >= drawn.ShapeCount)) drawn = fallback;
        }
        if (drawn == null) return null;
        omitted = drawn.Omitted;
        size = new PictureSize(drawn.OutputScale, drawn.Nesting);
        return drawn.ToSvg(widthPoints, heightPoints);

        SvgCanvas Play(bool plus, HashSet<int>? unmatched = null) {
            // A device with a fine grid, such as a printer, still shows a line of its thinnest pen.
            double hairline = Math.Max(1D, pixelsPerMillimeterX * 25.4D / 144D);
            var canvas = new SvgCanvas(pixelsPerMillimeterX, pixelsPerMillimeterY, viewLeft, viewTop, viewWidth, viewHeight, hairline) {
                Depth = depth, CancellationToken = cancellationToken, Budget = budget ?? new WorkBudget(), UnmatchedInversions = unmatched
            };
            EmfPlusPlayer? player = plus ? new EmfPlusPlayer(canvas) : null;
            int offset = 0;
            while (offset <= data.Length - 8) {
                canvas.Budget.CountRecord(cancellationToken);
                int type = ReadInt32(data, offset);
                int size = ReadInt32(data, offset + 4);
                if (type == 14 || size < 8) break;
                if (size > data.Length - offset) {
                    canvas.Omit("records after the end of a truncated file");
                    break;
                }
                if (player == null || !player.TryPlay(data, offset, type, size)) PlayEmfRecord(canvas, data, offset, type, size);
                offset += size;
            }
            HashSet<int>? open = canvas.Finish();
            return open == null || unmatched != null ? canvas : Play(plus, open);
        }
    }

    private static void PlayEmfRecord(SvgCanvas canvas, byte[] data, int offset, int type, int size) {
        DeviceContext state = canvas.State;
        int end = offset + size;
        // A record shorter than its fixed parameters would read them from the record after it.
        if (size < EmfMinimumSize(type)) return;
        switch (type) {
            case 2: // POLYBEZIER
            case 3: // POLYGON
            case 4: // POLYLINE
            case 5: // POLYBEZIERTO
            case 6: // POLYLINETO
                PlayEmfPoly(canvas, data, offset, end, type, compact: false);
                break;
            case 85: // POLYBEZIER16
            case 86: // POLYGON16
            case 87: // POLYLINE16
            case 88: // POLYBEZIERTO16
            case 89: // POLYLINETO16
                PlayEmfPoly(canvas, data, offset, end, type - 83, compact: true);
                break;
            case 7: // POLYPOLYLINE
            case 8: // POLYPOLYGON
                PlayEmfPolyPoly(canvas, data, offset, end, closed: type == 8, compact: false);
                break;
            case 90: // POLYPOLYLINE16
            case 91: // POLYPOLYGON16
                PlayEmfPolyPoly(canvas, data, offset, end, closed: type == 91, compact: true);
                break;
            case 9: state.WindowExtent = (ReadInt32(data, offset + 8), ReadInt32(data, offset + 12)); break;
            case 10: state.WindowOrigin = (ReadInt32(data, offset + 8), ReadInt32(data, offset + 12)); break;
            case 11: state.ViewportExtent = (ReadInt32(data, offset + 8), ReadInt32(data, offset + 12)); break;
            case 12: state.ViewportOrigin = (ReadInt32(data, offset + 8), ReadInt32(data, offset + 12)); break;
            case 17: {
                int mode = ReadInt32(data, offset + 8);
                if (mode is >= 1 and <= 8) {
                    // Changing to a fixed mapping resets the extents the scalable modes use.
                    if (mode != state.MapMode && mode < 7) {
                        state.WindowExtent = (1, 1);
                        state.ViewportExtent = (1, 1);
                    }
                    state.MapMode = mode;
                }
                break;
            }
            case 18: state.BackgroundMode = ReadInt32(data, offset + 8); break;
            case 20: state.ForegroundMix = ReadInt32(data, offset + 8); break;
            case 19: state.PolyFillMode = ReadInt32(data, offset + 8); break;
            case 22: state.TextAlign = ReadInt32(data, offset + 8); break;
            case 24: state.TextColor = ReadColor(canvas, data, offset + 8); break;
            case 25: state.BackgroundColor = ReadColor(canvas, data, offset + 8); break;
            case 27: { // MOVETOEX
                double x = ReadInt32(data, offset + 8), y = ReadInt32(data, offset + 12);
                state.Position = (x, y);
                if (canvas.Path != null) {
                    (double mx, double my) = canvas.Map(x, y);
                    canvas.AppendPathData("M" + Number(mx) + " " + Number(my));
                }
                break;
            }
            case 30: { // INTERSECTCLIPRECT
                double left = ReadInt32(data, offset + 8), top = ReadInt32(data, offset + 12);
                double right = ReadInt32(data, offset + 16), bottom = ReadInt32(data, offset + 20);
                canvas.IntersectClip(MappedRectanglePath(canvas, left, top, right, bottom), MappedAxisRectangle(canvas, left, top, right, bottom));
                break;
            }
            case 29: { // EXCLUDECLIPRECT
                (double left, double top, double right, double bottom) = ReadEmfRectangle(data, offset + 8);
                canvas.ExcludeClip(MappedRectanglePath(canvas, left, top, right, bottom));
                break;
            }
            case 26: // OFFSETCLIPRGN
                if (state.ClipIds != null && (ReadInt32(data, offset + 8) != 0 || ReadInt32(data, offset + 12) != 0)) canvas.Omit("OFFSETCLIPRGN");
                break;
            case 31: state.ViewportExtent = ScaleExtent(state.ViewportExtent, data, offset + 8); break; // SCALEVIEWPORTEXTEX
            case 32: state.WindowExtent = ScaleExtent(state.WindowExtent, data, offset + 8); break; // SCALEWINDOWEXTEX
            case 57: state.ArcDirection = ReadInt32(data, offset + 8); break;
            case 33: canvas.Save(); break;
            case 34: canvas.Restore(ReadInt32(data, offset + 8)); break;
            case 35: state.World = ReadEmfTransform(data, offset + 8); break;
            case 36: {
                Matrix transform = ReadEmfTransform(data, offset + 8);
                int mode = ReadInt32(data, offset + 32);
                state.World = mode switch {
                    1 => Matrix.Identity,
                    2 => Matrix.Then(transform, state.World),
                    3 => Matrix.Then(state.World, transform),
                    4 => transform,
                    _ => state.World
                };
                break;
            }
            case 37: SelectEmfObject(canvas, ReadUInt32(data, offset + 8)); break;
            case 38: { // CREATEPEN
                int index = ReadInt32(data, offset + 8);
                int style = ReadInt32(data, offset + 12);
                int width = ReadInt32(data, offset + 16);
                canvas.Objects[index] = new MetafilePen {
                    Style = style, Width = width, Cosmetic = width == 0,
                    Color = ReadColor(canvas, data, offset + 24)
                };
                break;
            }
            case 95: { // EXTCREATEPEN
                int index = ReadInt32(data, offset + 8);
                int style = ReadInt32(data, offset + 28);
                int width = ReadInt32(data, offset + 32);
                int brushStyle = ReadInt32(data, offset + 36);
                double[]? dashes = null;
                int entries = size >= 52 ? ReadInt32(data, offset + 48) : 0;
                if ((style & 0xF) == 7 && entries is > 0 and <= 16 && 52 + entries * 4 <= size) {
                    dashes = new double[entries];
                    for (int entry = 0; entry < entries; entry++) dashes[entry] = ReadUInt32(data, offset + 52 + entry * 4);
                }
                canvas.Objects[index] = new MetafilePen {
                    Style = brushStyle == 1 ? 5 : style, Width = width, Cosmetic = (style & 0x10000) == 0,
                    Color = ReadColor(canvas, data, offset + 40), Dashes = dashes
                };
                break;
            }
            case 39: { // CREATEBRUSHINDIRECT
                int index = ReadInt32(data, offset + 8);
                int style = ReadInt32(data, offset + 12);
                canvas.Objects[index] = new MetafileBrush {
                    Color = ReadColor(canvas, data, offset + 16), IsNull = style == 1, Hatch = style == 2 ? ReadInt32(data, offset + 20) : -1
                };
                break;
            }
            case 93: // CREATEMONOBRUSH
            case 94: // CREATEDIBPATTERNBRUSHPT
                canvas.Objects[ReadInt32(data, offset + 8)] = ReadPatternBrush(canvas, data, offset + ReadInt32(data, offset + 16), ReadInt32(data, offset + 20),
                    offset + ReadInt32(data, offset + 24), ReadInt32(data, offset + 28), end, deviceColors: type == 93 || ReadInt32(data, offset + 12) != 0, usage: type == 93 ? 0 : ReadInt32(data, offset + 12));
                break;
            case 48: { // SELECTPALETTE
                uint index = ReadUInt32(data, offset + 8);
                if (index == 0x8000000F) state.Palette = null;
                else if (canvas.Objects.TryGetValue(unchecked((int)index), out object? selected) && selected is MetafilePalette palette) state.Palette = palette;
                break;
            }
            case 49: // CREATEPALETTE
                canvas.Objects[ReadInt32(data, offset + 8)] = ReadPalette(canvas, data, offset + 16, ReadUInt16(data, offset + 14), end);
                break;
            case 50: // SETPALETTEENTRIES
            case 51: // RESIZEPALETTE
                if (!canvas.Objects.TryGetValue(ReadInt32(data, offset + 8), out object? changed) || changed is not MetafilePalette target) break;
                if (type == 51) ResizePalette(canvas, target, ReadUInt32(data, offset + 12));
                else if (size >= 20) WritePaletteEntries(canvas, target, data, offset + 20, ReadUInt32(data, offset + 12), ReadUInt32(data, offset + 16), end);
                break;
            case 40: canvas.Objects.Remove(ReadInt32(data, offset + 8)); break;
            case 42: { // ELLIPSE
                (double left, double top, double right, double bottom) = ReadEmfRectangle(data, offset + 8);
                DrawPath(canvas, EllipsePath(canvas, left, top, right, bottom), fill: true, stroke: true);
                break;
            }
            case 43: { // RECTANGLE
                (double left, double top, double right, double bottom) = ReadEmfRectangle(data, offset + 8);
                DrawPath(canvas, MappedRectanglePath(canvas, left, top, right, bottom), fill: true, stroke: true);
                break;
            }
            case 44: { // ROUNDRECT
                (double left, double top, double right, double bottom) = ReadEmfRectangle(data, offset + 8);
                DrawPath(canvas, RoundRectanglePath(canvas, left, top, right, bottom, ReadInt32(data, offset + 24), ReadInt32(data, offset + 28)),
                    fill: true, stroke: true);
                break;
            }
            case 54: { // LINETO
                double x = ReadInt32(data, offset + 8), y = ReadInt32(data, offset + 12);
                (double sx, double sy) = canvas.Map(state.Position.X, state.Position.Y);
                (double ex, double ey) = canvas.Map(x, y);
                if (canvas.Path != null) {
                    canvas.AppendPathData("L" + Number(ex) + " " + Number(ey));
                } else {
                    DrawPath(canvas, "M" + Number(sx) + " " + Number(sy) + "L" + Number(ex) + " " + Number(ey), fill: false, stroke: true, line: true);
                }
                state.Position = (x, y);
                break;
            }
            case 59: canvas.BeginPath(); break;
            case 60: canvas.LastPath = canvas.EndPath(); break;
            case 61: canvas.AppendPathData("Z"); break;
            case 68: // ABORTPATH
                canvas.EndPath();
                canvas.LastPath = null;
                break;
            case 62: // FILLPATH
            case 63: // STROKEANDFILLPATH
            case 64: { // STROKEPATH
                string? path = canvas.Path != null ? canvas.EndPath() : canvas.LastPath;
                canvas.LastPath = null;
                if (path != null) DrawPath(canvas, path, fill: type != 64, stroke: type != 62);
                break;
            }
            case 67: { // SELECTCLIPPATH
                string? path = canvas.Path != null ? canvas.EndPath() : canvas.LastPath;
                canvas.LastPath = null;
                if (!string.IsNullOrEmpty(path)) {
                    int mode = ReadInt32(data, offset + 8);
                    // ALTERNATE filling (the default) makes overlapping subpaths cut holes in the clip.
                    bool evenOdd = state.PolyFillMode != 2;
                    if (mode == 5) canvas.SetClip(path, null, nested: false, evenOdd);
                    else if (mode == 1) canvas.IntersectClip(path!, null, evenOdd);
                    else if (mode == 4) canvas.ExcludeClip(path!);
                    else canvas.Omit("SELECTCLIPPATH");
                }
                break;
            }
            case 75: PlayEmfClipRegion(canvas, data, offset, end); break;
            case 76: // BITBLT
            case 77: // STRETCHBLT
                PlayEmfBlit(canvas, data, offset, end, stretch: type == 77);
                break;
            case 81: PlayEmfStretchDib(canvas, data, offset, end); break;
            case 82: canvas.Objects[ReadInt32(data, offset + 8)] = ReadEmfFont(data, offset + 12, end); break;
            case 83: // EXTTEXTOUTA
            case 84: // EXTTEXTOUTW
                PlayEmfText(canvas, data, offset, end, wide: type == 84);
                break;
            case 15: { // SETPIXELV
                double x = ReadInt32(data, offset + 8), y = ReadInt32(data, offset + 12);
                FillRectangle(canvas, MappedRectanglePath(canvas, x, y, x + 1, y + 1), ReadColor(canvas, data, offset + 16));
                break;
            }
            case 41: { // ANGLEARC
                double x = ReadInt32(data, offset + 8), y = ReadInt32(data, offset + 12), radius = ReadUInt32(data, offset + 16);
                double start = -ReadSingle(data, offset + 20) * Math.PI / 180D, sweep = -ReadSingle(data, offset + 24) * Math.PI / 180D;
                DrawArcPath(canvas, x, y, radius, radius, start, ClampSweep(sweep), ArcKind.ArcTo);
                break;
            }
            case 45: // ARC
            case 46: // CHORD
            case 47: // PIE
            case 55: { // ARCTO
                (double left, double top, double right, double bottom) = ReadEmfRectangle(data, offset + 8);
                DrawArc(canvas, left, top, right, bottom, ReadInt32(data, offset + 24), ReadInt32(data, offset + 28),
                    ReadInt32(data, offset + 32), ReadInt32(data, offset + 36),
                    type == 45 ? ArcKind.Arc : type == 46 ? ArcKind.Chord : type == 47 ? ArcKind.Pie : ArcKind.ArcTo);
                break;
            }
            case 56: // POLYDRAW
            case 92: // POLYDRAW16
                PlayEmfPolyDraw(canvas, data, offset, end, compact: type == 92);
                break;
            case 71: // FILLRGN
            case 74: { // PAINTRGN
                int region = offset + (type == 71 ? 32 : 28);
                string? path = ReadEmfRegionPath(canvas, data, region, ReadInt32(data, offset + 24), end, logical: true);
                if (path == null) break;
                MetafileBrush? brush = type == 74 ? state.Brush
                    : canvas.Objects.TryGetValue(ReadInt32(data, offset + 28), out object? selected) ? selected as MetafileBrush : null;
                if (brush != null) FillPath(canvas, path, brush);
                break;
            }
            case 80: PlayEmfSetDibits(canvas, data, offset, end); break;
            case 108: PlayEmfSmallText(canvas, data, offset, end); break;
            case 114: PlayEmfAlphaBlend(canvas, data, offset, end); break;
            case 116: PlayEmfTransparentBlit(canvas, data, offset, end); break;
            case 118: PlayEmfGradientFill(canvas, data, offset, end); break;
            case 53: canvas.Omit("EXTFLOODFILL"); break;
            case 72: canvas.Omit("FRAMERGN"); break;
            case 73: { // INVERTRGN
                string? path = ReadEmfRegionPath(canvas, data, offset + 28, ReadInt32(data, offset + 24), end, logical: true);
                if (path != null) canvas.Invert("INVERTRGN", path, new MetafileBrush { Color = 0xFFFFFF });
                break;
            }
            case 78: canvas.Omit("MASKBLT"); break;
            case 79: canvas.Omit("PLGBLT"); break;
            case 96: // POLYTEXTOUTA
            case 97: canvas.Omit("POLYTEXTOUT"); break;
        }
    }

    /// <summary>The fixed bytes a supported record reads before any variable-length payload.</summary>
    private static int EmfMinimumSize(int type) => type switch {
        18 or 19 or 20 or 22 or 24 or 25 or 17 or 34 or 37 or 40 or 57 or 67 or 48 => 12,
        9 or 10 or 11 or 12 or 26 or 27 or 54 or 49 or 50 or 51 => 16,
        15 => 20,
        2 or 3 or 4 or 5 or 6 or 85 or 86 or 87 or 88 or 89 or 56 or 92 or 41 or 73 => 28,
        29 or 30 or 31 or 32 or 38 or 39 or 42 or 43 => 24,
        44 or 35 or 7 or 8 or 90 or 91 or 71 or 74 or 93 or 94 => 32,
        36 => 36,
        45 or 46 or 47 or 55 or 118 => 40,
        95 => 44,
        81 => 80,
        80 or 83 or 84 => 76,
        76 or 77 => 100,
        114 or 116 => 108,
        75 => 16,
        108 => 36,
        _ => 8
    };

    private static (double X, double Y) ScaleExtent((double X, double Y) extent, byte[] data, int offset) {
        int xNumerator = ReadInt32(data, offset), xDenominator = ReadInt32(data, offset + 4);
        int yNumerator = ReadInt32(data, offset + 8), yDenominator = ReadInt32(data, offset + 12);
        return xNumerator == 0 || xDenominator == 0 || yNumerator == 0 || yDenominator == 0
            ? extent
            : (extent.X * xNumerator / xDenominator, extent.Y * yNumerator / yDenominator);
    }

    private static Matrix ReadEmfTransform(byte[] data, int offset) => new(
        ReadSingle(data, offset), ReadSingle(data, offset + 4), ReadSingle(data, offset + 8),
        ReadSingle(data, offset + 12), ReadSingle(data, offset + 16), ReadSingle(data, offset + 20));

    private static (double Left, double Top, double Right, double Bottom) ReadEmfRectangle(byte[] data, int offset) =>
        (ReadInt32(data, offset), ReadInt32(data, offset + 4), ReadInt32(data, offset + 8), ReadInt32(data, offset + 12));

    private static void SelectEmfObject(SvgCanvas canvas, uint index) {
        DeviceContext state = canvas.State;
        if ((index & 0x80000000) != 0) {
            int stock = (int)(index & 0x7FFFFFFF);
            if (stock <= 5) state.Brush = StockBrush(stock);
            else if (stock == 6) state.Pen = new MetafilePen { Color = 0xFFFFFF, Cosmetic = true };
            else if (stock == 7) state.Pen = new MetafilePen { Color = 0, Cosmetic = true };
            else if (stock == 8) state.Pen = new MetafilePen { Style = 5, Cosmetic = true };
            else if (stock == 18) state.Brush = new MetafileBrush { Color = 0xFFFFFF };
            else if (stock == 19) state.Pen = new MetafilePen { Color = 0, Cosmetic = true };
            return;
        }

        if (!canvas.Objects.TryGetValue((int)index, out object? selected)) return;
        switch (selected) {
            case MetafilePen pen: state.Pen = pen; break;
            case MetafileBrush brush: state.Brush = brush; break;
            case MetafileFont font: state.Font = font; break;
        }
    }

    private static List<(double X, double Y)> ReadEmfPoints(byte[] data, int offset, int count, int end, bool compact) {
        int pointSize = compact ? 4 : 8;
        if (count < 0 || (long)count * pointSize > end - offset) throw new InvalidDataException("The metafile point list is longer than its record.");
        var points = new List<(double X, double Y)>(count);
        for (int index = 0; index < count; index++) {
            int position = offset + index * pointSize;
            points.Add(compact
                ? (ReadInt16(data, position), ReadInt16(data, position + 2))
                : (ReadInt32(data, position), ReadInt32(data, position + 4)));
        }
        return points;
    }

    /// <summary>Plays the single polygon, polyline and Bezier records (kind: 2 Bezier, 3 polygon, 4 polyline, 5 Bezier to, 6 polyline to).</summary>
    private static void PlayEmfPoly(SvgCanvas canvas, byte[] data, int offset, int end, int kind, bool compact) {
        int count = ReadInt32(data, offset + 24);
        List<(double X, double Y)> points = ReadEmfPoints(data, offset + 28, count, end, compact);
        if (points.Count == 0) return;
        DeviceContext state = canvas.State;
        switch (kind) {
            case 2:
                DrawPath(canvas, PolyPath(canvas, new[] { points[0] }, close: false) + BezierPath(canvas, points, 1), fill: false, stroke: true);
                break;
            case 3:
                DrawPath(canvas, PolyPath(canvas, points, close: true), fill: true, stroke: true);
                break;
            case 4:
                DrawPath(canvas, PolyPath(canvas, points, close: false), fill: false, stroke: true);
                break;
            case 5:
            case 6: {
                var withStart = new List<(double X, double Y)>(points.Count + 1) { state.Position };
                withStart.AddRange(points);
                string pathData = kind == 5
                    ? BezierPath(canvas, withStart, 1)
                    : PolyPath(canvas, points, close: false, startCommand: "L");
                if (canvas.Path != null) {
                    canvas.AppendPathData(pathData);
                } else {
                    (double sx, double sy) = canvas.Map(state.Position.X, state.Position.Y);
                    DrawPath(canvas, "M" + Number(sx) + " " + Number(sy) + pathData, fill: false, stroke: true);
                }
                state.Position = points[points.Count - 1];
                break;
            }
        }
    }

    private static void PlayEmfPolyPoly(SvgCanvas canvas, byte[] data, int offset, int end, bool closed, bool compact) {
        int polygons = ReadInt32(data, offset + 24);
        int total = ReadInt32(data, offset + 28);
        if (polygons < 0 || (long)polygons * 4 > end - offset - 32) throw new InvalidDataException("The metafile polygon list is longer than its record.");
        List<(double X, double Y)> points = ReadEmfPoints(data, offset + 32 + polygons * 4, total, end, compact);
        var path = new StringBuilder();
        int start = 0;
        for (int polygon = 0; polygon < polygons; polygon++) {
            int count = ReadInt32(data, offset + 32 + polygon * 4);
            if (count < 0 || start + count > points.Count) break;
            path.Append(PolyPath(canvas, points.GetRange(start, count), close: closed));
            start += count;
        }
        DrawPath(canvas, path.ToString(), fill: closed, stroke: true);
    }

    private static void PlayEmfClipRegion(SvgCanvas canvas, byte[] data, int offset, int end) {
        int regionSize = ReadInt32(data, offset + 8);
        int mode = ReadInt32(data, offset + 12);
        if (regionSize < 32) {
            if (mode == 5) canvas.SetClip(null, null, nested: false);
            return;
        }

        string? path = ReadEmfRegionPath(canvas, data, offset + 16, regionSize, end, logical: false);
        if (path == null) return;
        // The bounds of a region of at most one rectangle are the region itself.
        double scale = canvas.OutputScale;
        (double, double, double, double)? box = ReadInt32(data, offset + 24) switch {
            0 => (0, 0, 0, 0),
            1 => (ReadInt32(data, offset + 48) * scale, ReadInt32(data, offset + 52) * scale, ReadInt32(data, offset + 56) * scale, ReadInt32(data, offset + 60) * scale),
            _ => null
        };
        if (mode == 5) canvas.SetClip(path, box, nested: false);
        else if (mode == 1) canvas.IntersectClip(path, box);
        else if (mode == 4) canvas.ExcludeClip(path);
        else if (mode != 2 || canvas.State.ClipIds != null) canvas.Omit("EXTSELECTCLIPRGN");
    }

    /// <summary>The rectangles of a region as one path. Clip regions are in device units, drawn regions in logical units.</summary>
    private static string? ReadEmfRegionPath(SvgCanvas canvas, byte[] data, int header, int regionSize, int end, bool logical) {
        if (regionSize < 32 || regionSize > end - header) return null;
        int count = ReadInt32(data, header + 8);
        if (count < 0 || (long)count * 16 > regionSize - 32) return null;
        if (count == 0) return "M0 0Z";
        var path = new StringBuilder();
        for (int index = 0; index < count; index++) {
            int rectangle = header + 32 + index * 16;
            double left = ReadInt32(data, rectangle), top = ReadInt32(data, rectangle + 4);
            double right = ReadInt32(data, rectangle + 8), bottom = ReadInt32(data, rectangle + 12);
            double scale = canvas.OutputScale;
            path.Append(logical ? MappedRectanglePath(canvas, left, top, right, bottom) : RectanglePath(left * scale, top * scale, right * scale, bottom * scale));
        }
        return path.ToString();
    }

    private static void PlayEmfPolyDraw(SvgCanvas canvas, byte[] data, int offset, int end, bool compact) {
        int count = ReadInt32(data, offset + 24);
        List<(double X, double Y)> points = ReadEmfPoints(data, offset + 28, count, end, compact);
        int types = offset + 28 + count * (compact ? 4 : 8);
        if (count == 0 || types > end - count) return;
        var path = new StringBuilder();
        for (int index = 0; index < count; index++) {
            int type = data[types + index] & 6;
            if (index == 0 && type != 6) path.Append(PolyPath(canvas, new[] { canvas.State.Position }, close: false));
            if (type == 4 && index + 2 < count) {
                path.Append(BezierPath(canvas, points.GetRange(index, 3), 0));
                index += 2;
            } else {
                path.Append(PolyPath(canvas, new[] { points[index] }, close: false, startCommand: type == 6 ? "M" : "L"));
            }
            if ((data[types + index] & 1) != 0) path.Append('Z');
        }
        DrawPath(canvas, path.ToString(), fill: false, stroke: true);
        canvas.State.Position = points[count - 1];
    }

    /// <summary>The bitmap a record carries through header and bits offsets relative to the record.</summary>
    private static BitmapSource ReadEmfBitmap(byte[] data, int offset, int end, int fields) {
        int infoOffset = ReadInt32(data, offset + fields), infoSize = ReadInt32(data, offset + fields + 4);
        int bitsOffset = ReadInt32(data, offset + fields + 8), bitsSize = ReadInt32(data, offset + fields + 12);
        bool inside = infoOffset >= 8 && bitsOffset >= 8 && infoSize > 0 && bitsSize > 0 &&
            infoOffset <= end - offset - infoSize && bitsOffset <= end - offset - bitsSize;
        return inside ? new BitmapSource(data, offset + infoOffset, infoSize, offset + bitsOffset, bitsSize) : default;
    }

    private static void PlayEmfBlit(SvgCanvas canvas, byte[] data, int offset, int end, bool stretch) {
        double x = ReadInt32(data, offset + 24), y = ReadInt32(data, offset + 28);
        double width = ReadInt32(data, offset + 32), height = ReadInt32(data, offset + 36);
        uint operation = ReadUInt32(data, offset + 40);
        BitmapSource source = ReadEmfBitmap(data, offset, end, 84);
        if (ReadInt32(data, offset + 88) == 0 || ReadInt32(data, offset + 96) == 0) {
            FillByOperation(canvas, x, y, width, height, operation);
            return;
        }

        bool sized = stretch && offset + 108 <= end;
        DrawBitmap(canvas, source, new BitmapPlacement(x, y, width, height) {
            SourceX = ReadInt32(data, offset + 44), SourceY = ReadInt32(data, offset + 48),
            SourceWidth = sized ? ReadInt32(data, offset + 100) : (int)width, SourceHeight = sized ? ReadInt32(data, offset + 104) : (int)height,
            Operation = operation, Usage = ReadInt32(data, offset + 80)
        });
    }

    private static void PlayEmfStretchDib(SvgCanvas canvas, byte[] data, int offset, int end) =>
        DrawBitmap(canvas, ReadEmfBitmap(data, offset, end, 48), new BitmapPlacement(ReadInt32(data, offset + 24), ReadInt32(data, offset + 28),
            ReadInt32(data, offset + 72), ReadInt32(data, offset + 76)) {
            SourceX = ReadInt32(data, offset + 32), SourceY = ReadInt32(data, offset + 36),
            SourceWidth = ReadInt32(data, offset + 40), SourceHeight = ReadInt32(data, offset + 44),
            Usage = ReadInt32(data, offset + 64), Operation = ReadUInt32(data, offset + 68), FromBottom = true
        });

    private static void PlayEmfSetDibits(SvgCanvas canvas, byte[] data, int offset, int end) {
        int width = ReadInt32(data, offset + 40), height = ReadInt32(data, offset + 44);
        int startScan = ReadInt32(data, offset + 68);
        if (startScan != 0) {
            canvas.Omit("SETDIBITSTODEVICE");
            return;
        }
        // The bitmap covers its own size in device pixels, whatever the mapping mode.
        (double x0, double y0) = canvas.Map(ReadInt32(data, offset + 24), ReadInt32(data, offset + 28));
        double pixel = canvas.OutputScale;
        DrawBitmap(canvas, ReadEmfBitmap(data, offset, end, 48), new BitmapPlacement(0, 0, width, height) {
            SourceX = ReadInt32(data, offset + 32), SourceY = ReadInt32(data, offset + 36), SourceWidth = width, SourceHeight = height,
            Usage = ReadInt32(data, offset + 64), FromBottom = true,
            Target = ((x0, y0), (x0 + width * pixel, y0), (x0, y0 + height * pixel))
        });
    }

    private static void PlayEmfAlphaBlend(SvgCanvas canvas, byte[] data, int offset, int end) {
        uint blend = ReadUInt32(data, offset + 40);
        DrawBitmap(canvas, ReadEmfBitmap(data, offset, end, 84), new BitmapPlacement(ReadInt32(data, offset + 24), ReadInt32(data, offset + 28),
            ReadInt32(data, offset + 32), ReadInt32(data, offset + 36)) {
            SourceX = ReadInt32(data, offset + 44), SourceY = ReadInt32(data, offset + 48),
            SourceWidth = ReadInt32(data, offset + 100), SourceHeight = ReadInt32(data, offset + 104),
            Opacity = (blend >> 16 & 0xFF) / 255D, PremultipliedAlpha = (blend >> 24 & 1) != 0
        });
    }

    private static void PlayEmfTransparentBlit(SvgCanvas canvas, byte[] data, int offset, int end) =>
        DrawBitmap(canvas, ReadEmfBitmap(data, offset, end, 84), new BitmapPlacement(ReadInt32(data, offset + 24), ReadInt32(data, offset + 28),
            ReadInt32(data, offset + 32), ReadInt32(data, offset + 36)) {
            SourceX = ReadInt32(data, offset + 44), SourceY = ReadInt32(data, offset + 48),
            SourceWidth = ReadInt32(data, offset + 100), SourceHeight = ReadInt32(data, offset + 104),
            TransparentColor = ReadColor(canvas, data, offset + 40)
        });

    private static void PlayEmfGradientFill(SvgCanvas canvas, byte[] data, int offset, int end) {
        int vertices = ReadInt32(data, offset + 24), count = ReadInt32(data, offset + 28), mode = ReadInt32(data, offset + 32);
        if (mode is < 0 or > 2 || canvas.Muted) return;
        int table = offset + 36;
        if (vertices < 0 || count < 0 || (long)vertices * 16 + (long)count * (mode == 2 ? 12 : 8) > end - table) return;
        if (mode == 2) {
            DrawTriangles();
            return;
        }
        for (int index = 0; index < count; index++) {
            int pair = table + vertices * 16 + index * 8;
            uint first = ReadUInt32(data, pair), second = ReadUInt32(data, pair + 4);
            if (first >= vertices || second >= vertices) continue;
            int start = table + (int)first * 16, stop = table + (int)second * 16;
            double left = ReadInt32(data, start), top = ReadInt32(data, start + 4), right = ReadInt32(data, stop), bottom = ReadInt32(data, stop + 4);
            (double x1, double y1) = canvas.Map(left, top);
            (double x2, double y2) = mode == 0 ? canvas.Map(right, top) : canvas.Map(left, bottom);
            string id = canvas.AddDefinition(name => LinearGradient(name, x1, y1, x2, y2, "pad",
                new[] { new GradientStop(0, VertexColor(start), 1), new GradientStop(1, VertexColor(stop), 1) }));
            canvas.AddElement("<path d=\"" + MappedRectanglePath(canvas, left, top, right, bottom) + "\" fill=\"url(#" + id + ")\" stroke=\"none\"/>");
        }

        // A mesh of triangles with a colour in every corner.
        void DrawTriangles() {
            GradientFan? fan = null;
            for (int index = 0; index < count; index++) {
                int corners = table + vertices * 16 + index * 12;
                uint a = ReadUInt32(data, corners), b = ReadUInt32(data, corners + 4), c = ReadUInt32(data, corners + 8);
                if (a >= vertices || b >= vertices || c >= vertices) continue;
                fan ??= new GradientFan(canvas, _ => Array.Empty<(double, uint)>(), opaque: true);
                fan.Add(Corner(a), CornerColor(a), Corner(b), CornerColor(b), Corner(c), CornerColor(c));
                if (fan.Parts < MaximumGradientParts) continue;
                canvas.AddElement("<g>" + fan + "</g>", ElementNestingDepth + 1);
                fan = null;
            }
            if (fan != null) canvas.AddElement("<g>" + fan + "</g>", ElementNestingDepth + 1);
        }

        (double X, double Y) Corner(uint vertex) => canvas.Map(ReadInt32(data, table + (int)vertex * 16), ReadInt32(data, table + (int)vertex * 16 + 4));

        uint CornerColor(uint vertex) => 0xFF000000 | (uint)ColorRef((uint)VertexColor(table + (int)vertex * 16));

        int VertexColor(int vertex) => data[vertex + 9] | data[vertex + 11] << 8 | data[vertex + 13] << 16;
    }

    private static void PlayEmfSmallText(SvgCanvas canvas, byte[] data, int offset, int end) {
        double x = ReadInt32(data, offset + 8), y = ReadInt32(data, offset + 12);
        int count = ReadInt32(data, offset + 16), options = ReadInt32(data, offset + 20);
        int text = offset + 36 + ((options & 0x100) == 0 ? 16 : 0);
        bool small = (options & 0x200) != 0;
        if (count <= 0 || (long)count * (small ? 1 : 2) > end - text || (options & 0x10) != 0) return;
        // Small characters are the low bytes of UTF-16 text.
        var value = new StringBuilder(count);
        for (int index = 0; index < count; index++) value.Append(small ? (char)data[text + index] : (char)ReadUInt16(data, text + index * 2));
        DrawText(canvas, x, y, value.ToString(), null);
    }

    private static MetafileFont ReadEmfFont(byte[] data, int offset, int end) {
        if (end - offset < 28) return new MetafileFont { Height = 12 };
        var font = new MetafileFont {
            Height = ReadInt32(data, offset),
            Width = ReadInt32(data, offset + 4),
            Escapement = ReadInt32(data, offset + 8),
            Weight = ReadInt32(data, offset + 16),
            Italic = data[offset + 20] != 0,
            Underline = data[offset + 21] != 0,
            StrikeOut = data[offset + 22] != 0,
            Charset = data[offset + 23]
        };
        var name = new StringBuilder();
        for (int index = 0; index < 32 && offset + 28 + index * 2 + 2 <= end; index++) {
            char character = (char)ReadUInt16(data, offset + 28 + index * 2);
            if (character == '\0') break;
            name.Append(character);
        }
        font.FaceName = name.ToString().Trim();
        return font;
    }

    private static void PlayEmfText(SvgCanvas canvas, byte[] data, int offset, int end, bool wide) {
        int text = offset + 36;
        double x = ReadInt32(data, text), y = ReadInt32(data, text + 4);
        int count = ReadInt32(data, text + 8);
        int stringOffset = ReadInt32(data, text + 12);
        int options = ReadInt32(data, text + 16);
        int advancesOffset = ReadInt32(data, text + 36);
        double left = ReadInt32(data, text + 20), top = ReadInt32(data, text + 24);
        double right = ReadInt32(data, text + 28), bottom = ReadInt32(data, text + 32);
        bool hasRectangle = right > left && bottom > top;
        if ((options & 0x2) != 0 && hasRectangle) {
            FillRectangle(canvas, MappedRectanglePath(canvas, left, top, right, bottom), canvas.State.BackgroundColor);
        }

        if (count <= 0) return;
        if ((options & 0x10) != 0) {
            canvas.Omit("text by glyph index");
            return;
        }
        int characterSize = wide ? 2 : 1;
        if (stringOffset < 0 || (long)stringOffset + (long)count * characterSize > end - offset) return;
        string? value = null;
        if (wide) {
            var builder = new StringBuilder(count);
            for (int index = 0; index < count; index++) builder.Append((char)ReadUInt16(data, offset + stringOffset + index * 2));
            value = builder.ToString();
        }

        List<double>? advances = null, verticalAdvances = null;
        bool pairs = (options & 0x2000) != 0; // ETO_PDY: each advance is an x and y pair.
        int advanceSize = pairs ? 8 : 4;
        if (advancesOffset > 0 && (long)advancesOffset + (long)count * advanceSize <= end - offset) {
            advances = new List<double>(count);
            if (pairs) verticalAdvances = new List<double>(count);
            for (int index = 0; index < count; index++) {
                int advance = offset + advancesOffset + index * advanceSize;
                advances.Add(ReadInt32(data, advance));
                verticalAdvances?.Add(ReadInt32(data, advance + 4));
            }
        }

        value ??= DecodeAnsi(data, offset + stringOffset, count, canvas.State.Font.Charset, advances);
        DrawClippedText(canvas, x, y, value, advances, verticalAdvances, (options & 0x4) != 0 && hasRectangle ? (left, top, right, bottom) : null);
    }
}
