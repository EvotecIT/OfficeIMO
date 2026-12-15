using System.Text;
using System.Threading;

namespace OfficeIMO.Drawing;

internal static partial class OfficeMetafileSvgConverter {
    private static string? ConvertEmf(byte[] data, out bool complete, CancellationToken cancellationToken) {
        complete = false;
        int boundsLeft = ReadInt32(data, 8), boundsTop = ReadInt32(data, 12), boundsRight = ReadInt32(data, 16), boundsBottom = ReadInt32(data, 20);
        int frameLeft = ReadInt32(data, 24), frameTop = ReadInt32(data, 28), frameRight = ReadInt32(data, 32), frameBottom = ReadInt32(data, 36);
        int deviceWidth = ReadInt32(data, 72), deviceHeight = ReadInt32(data, 76);
        int millimetersWidth = ReadInt32(data, 80), millimetersHeight = ReadInt32(data, 84);
        double pixelsPerMillimeterX = deviceWidth > 0 && millimetersWidth > 0 ? deviceWidth / (double)millimetersWidth : 96D / 25.4D;
        double pixelsPerMillimeterY = deviceHeight > 0 && millimetersHeight > 0 ? deviceHeight / (double)millimetersHeight : 96D / 25.4D;
        int headerSize = ReadInt32(data, 4);
        // The micrometer device size refines the millimeter size when the header carries it.
        if (headerSize >= 108) {
            int micrometersWidth = ReadInt32(data, 100), micrometersHeight = ReadInt32(data, 104);
            if (deviceWidth > 0 && micrometersWidth > 0) pixelsPerMillimeterX = deviceWidth * 1000D / micrometersWidth;
            if (deviceHeight > 0 && micrometersHeight > 0) pixelsPerMillimeterY = deviceHeight * 1000D / micrometersHeight;
        }

        var canvas = new SvgCanvas(pixelsPerMillimeterX, pixelsPerMillimeterY);
        int offset = 0;
        int records = 0;
        while (offset <= data.Length - 8) {
            if (++records > MaximumRecordCount) throw new InvalidDataException("The metafile has too many records.");
            if ((records & 1023) == 0) cancellationToken.ThrowIfCancellationRequested();
            int type = ReadInt32(data, offset);
            int size = ReadInt32(data, offset + 4);
            if (size < 8 || size > data.Length - offset) break;
            if (type == 14) break;
            PlayEmfRecord(canvas, data, offset, type, size);
            offset += size;
        }

        if (!canvas.HasContent) return null;
        complete = !canvas.SkippedDrawing;
        double viewLeft, viewTop, viewWidth, viewHeight;
        if (frameRight > frameLeft && frameBottom > frameTop) {
            viewLeft = frameLeft / 100D * pixelsPerMillimeterX;
            viewTop = frameTop / 100D * pixelsPerMillimeterY;
            viewWidth = (frameRight - frameLeft) / 100D * pixelsPerMillimeterX;
            viewHeight = (frameBottom - frameTop) / 100D * pixelsPerMillimeterY;
        } else if (boundsRight > boundsLeft && boundsBottom > boundsTop) {
            viewLeft = boundsLeft;
            viewTop = boundsTop;
            viewWidth = boundsRight - boundsLeft + 1;
            viewHeight = boundsBottom - boundsTop + 1;
        } else {
            return null;
        }

        double widthPoints = frameRight > frameLeft ? (frameRight - frameLeft) / 2540D * 72D : viewWidth * 0.75D;
        double heightPoints = frameBottom > frameTop ? (frameBottom - frameTop) / 2540D * 72D : viewHeight * 0.75D;
        return canvas.ToSvg(viewLeft, viewTop, viewWidth, viewHeight, widthPoints, heightPoints);
    }

    private static void PlayEmfRecord(SvgCanvas canvas, byte[] data, int offset, int type, int size) {
        DeviceContext state = canvas.State;
        int end = offset + size;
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
            case 24: state.TextColor = ReadInt32(data, offset + 8) & 0xFFFFFF; break;
            case 25: state.BackgroundColor = ReadInt32(data, offset + 8) & 0xFFFFFF; break;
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
                    Color = ReadInt32(data, offset + 24) & 0xFFFFFF
                };
                break;
            }
            case 95: { // EXTCREATEPEN
                int index = ReadInt32(data, offset + 8);
                int style = ReadInt32(data, offset + 28);
                int width = ReadInt32(data, offset + 32);
                int brushStyle = ReadInt32(data, offset + 36);
                canvas.Objects[index] = new MetafilePen {
                    Style = brushStyle == 1 ? 5 : style, Width = width, Cosmetic = (style & 0x10000) == 0,
                    Color = ReadInt32(data, offset + 40) & 0xFFFFFF
                };
                break;
            }
            case 39: { // CREATEBRUSHINDIRECT
                int index = ReadInt32(data, offset + 8);
                int style = ReadInt32(data, offset + 12);
                canvas.Objects[index] = new MetafileBrush { Color = ReadInt32(data, offset + 16) & 0xFFFFFF, IsNull = style == 1 };
                break;
            }
            case 93: // CREATEMONOBRUSH
            case 94: // CREATEDIBPATTERNBRUSHPT
                canvas.Objects[ReadInt32(data, offset + 8)] = new MetafileBrush { Color = 0x808080 };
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
                    DrawPath(canvas, "M" + Number(sx) + " " + Number(sy) + "L" + Number(ex) + " " + Number(ey), fill: false, stroke: true);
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
            case 15: // SETPIXELV
            case 41: // ANGLEARC
            case 45: // ARC
            case 46: // CHORD
            case 47: // PIE
            case 53: // EXTFLOODFILL
            case 55: // ARCTO
            case 56: // POLYDRAW
            case 71: // FILLRGN
            case 72: // FRAMERGN
            case 73: // INVERTRGN
            case 74: // PAINTRGN
            case 78: // MASKBLT
            case 79: // PLGBLT
            case 80: // SETDIBITSTODEVICE
            case 92: // POLYDRAW16
            case 96: // POLYTEXTOUTA
            case 97: // POLYTEXTOUTW
            case 108: // SMALLTEXTOUT
            case 114: // ALPHABLEND
            case 116: // TRANSPARENTBLT
            case 118: // GRADIENTFILL
                canvas.SkippedDrawing = true;
                break;
        }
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

        int header = offset + 16;
        if (regionSize > end - header) return;
        int count = ReadInt32(data, header + 8);
        if (count < 0 || (long)count * 16 > regionSize - 32) return;
        var path = new StringBuilder();
        double left = double.MaxValue, top = double.MaxValue, right = double.MinValue, bottom = double.MinValue;
        for (int index = 0; index < count; index++) {
            int rectangle = header + 32 + index * 16;
            double l = ReadInt32(data, rectangle), t = ReadInt32(data, rectangle + 4), r = ReadInt32(data, rectangle + 8), b = ReadInt32(data, rectangle + 12);
            path.Append(RectanglePath(l, t, r, b));
            left = Math.Min(left, l); top = Math.Min(top, t); right = Math.Max(right, r); bottom = Math.Max(bottom, b);
        }
        if (count == 0) {
            path.Append("M0 0Z");
            left = top = right = bottom = 0;
        }

        // Region rectangles are in device units already.
        (double, double, double, double)? box = count <= 1 ? (left, top, right, bottom) : null;
        if (mode == 5) canvas.SetClip(path.ToString(), box, nested: false);
        else if (mode == 1) canvas.IntersectClip(path.ToString(), box);
    }

    private static void PlayEmfBlit(SvgCanvas canvas, byte[] data, int offset, int end, bool stretch) {
        double x = ReadInt32(data, offset + 24), y = ReadInt32(data, offset + 28);
        double width = ReadInt32(data, offset + 32), height = ReadInt32(data, offset + 36);
        uint operation = ReadUInt32(data, offset + 40);
        int sourceX = ReadInt32(data, offset + 44), sourceY = ReadInt32(data, offset + 48);
        int infoOffset = ReadInt32(data, offset + 84), infoSize = ReadInt32(data, offset + 88);
        int bitsOffset = ReadInt32(data, offset + 92), bitsSize = ReadInt32(data, offset + 96);
        if (infoSize == 0 || bitsSize == 0) {
            int? color = operation switch {
                0x00F00021 => canvas.State.Brush.IsNull ? null : canvas.State.Brush.Color,
                0x00000042 => 0,
                0x00FF0062 => 0xFFFFFF,
                _ => null
            };
            if (color is int fill) FillRectangle(canvas, MappedRectanglePath(canvas, x, y, x + width, y + height), fill);
            return;
        }

        if (operation != 0x00CC0020) return;
        int sourceWidth = stretch && offset + 108 <= end ? ReadInt32(data, offset + 100) : (int)width;
        int sourceHeight = stretch && offset + 108 <= end ? ReadInt32(data, offset + 104) : (int)height;
        if (infoOffset > end - offset || bitsOffset > end - offset) return;
        DrawBitmap(canvas, data, offset + infoOffset, infoSize, offset + bitsOffset, bitsSize, x, y, width, height,
            sourceX, sourceY, sourceWidth, sourceHeight);
    }

    private static void PlayEmfStretchDib(SvgCanvas canvas, byte[] data, int offset, int end) {
        double x = ReadInt32(data, offset + 24), y = ReadInt32(data, offset + 28);
        int sourceX = ReadInt32(data, offset + 32), sourceY = ReadInt32(data, offset + 36);
        int sourceWidth = ReadInt32(data, offset + 40), sourceHeight = ReadInt32(data, offset + 44);
        int infoOffset = ReadInt32(data, offset + 48), infoSize = ReadInt32(data, offset + 52);
        int bitsOffset = ReadInt32(data, offset + 56), bitsSize = ReadInt32(data, offset + 60);
        int usage = ReadInt32(data, offset + 64);
        uint operation = ReadUInt32(data, offset + 68);
        double width = ReadInt32(data, offset + 72), height = ReadInt32(data, offset + 76);
        if (usage != 0 || operation != 0x00CC0020 || infoOffset > end - offset || bitsOffset > end - offset) return;
        DrawBitmap(canvas, data, offset + infoOffset, infoSize, offset + bitsOffset, bitsSize, x, y, width, height,
            sourceX, sourceY, sourceWidth, sourceHeight);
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

        if (count <= 0 || (options & 0x10) != 0) return;
        int characterSize = wide ? 2 : 1;
        if (stringOffset < 0 || (long)stringOffset + (long)count * characterSize > end - offset) return;
        string value;
        if (wide) {
            var builder = new StringBuilder(count);
            for (int index = 0; index < count; index++) builder.Append((char)ReadUInt16(data, offset + stringOffset + index * 2));
            value = builder.ToString();
        } else {
            value = DecodeAnsi(data, offset + stringOffset, count, canvas.State.Font.Charset);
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

        DrawClippedText(canvas, x, y, value, advances, verticalAdvances, (options & 0x4) != 0 && hasRectangle ? (left, top, right, bottom) : null);
    }
}
