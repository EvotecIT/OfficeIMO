using System.Text;
using System.Threading;

namespace OfficeIMO.Drawing;

internal static partial class OfficeMetafileSvgConverter {
    private const uint WmfPlaceableKey = 0x9AC6CDD7;

    private static string? ConvertWmf(byte[] data, out bool complete, CancellationToken cancellationToken) {
        complete = false;
        bool placeable = ReadUInt32(data, 0) == WmfPlaceableKey;
        int header = placeable ? 22 : 0;
        double left, top, right, bottom, unitsPerInch;
        if (placeable) {
            left = ReadInt16(data, 6);
            top = ReadInt16(data, 8);
            right = ReadInt16(data, 10);
            bottom = ReadInt16(data, 12);
            unitsPerInch = ReadUInt16(data, 14);
        } else if (TryFindWmfWindow(data, header, cancellationToken, out left, out top, out right, out bottom)) {
            unitsPerInch = 1440;
        } else {
            return null;
        }

        if (right < left) (left, right) = (right, left);
        if (bottom < top) (top, bottom) = (bottom, top);
        if (right - left <= 0 || bottom - top <= 0) return null;
        if (unitsPerInch <= 0) unitsPerInch = 1440;

        int headerWords = ReadUInt16(data, header + 2);
        var canvas = new SvgCanvas(1, 1);
        DeviceContext state = canvas.State;
        // The picture frame is the viewport; records place their logical window onto it.
        state.MapMode = 8;
        state.ViewportOrigin = (left, top);
        state.ViewportExtent = (right - left, bottom - top);
        state.WindowOrigin = (left, top);
        state.WindowExtent = (right - left, bottom - top);
        var objects = new WmfObjectTable();

        int offset = header + headerWords * 2;
        int records = 0;
        while (offset <= data.Length - 6) {
            if (++records > MaximumRecordCount) throw new InvalidDataException("The metafile has too many records.");
            if ((records & 1023) == 0) cancellationToken.ThrowIfCancellationRequested();
            long words = ReadUInt32(data, offset);
            int function = ReadUInt16(data, offset + 4);
            if (words < 3 || words * 2 > data.Length - offset) break;
            if (function == 0) break;
            PlayWmfRecord(canvas, objects, data, offset, (int)(words * 2), function);
            offset += (int)(words * 2);
        }

        if (!canvas.HasContent) return null;
        complete = !canvas.SkippedDrawing;
        return canvas.ToSvg(left, top, right - left, bottom - top,
            (right - left) / unitsPerInch * 72D, (bottom - top) / unitsPerInch * 72D);
    }

    private static bool TryFindWmfWindow(byte[] data, int header, CancellationToken cancellationToken,
        out double left, out double top, out double right, out double bottom) {
        left = top = right = bottom = 0;
        bool hasOrigin = false, hasExtent = false;
        int offset = header + ReadUInt16(data, header + 2) * 2;
        int records = 0;
        while (offset <= data.Length - 6 && !(hasOrigin && hasExtent)) {
            // The scan reads the same records as playback, so it runs under the same limits.
            if (++records > MaximumRecordCount) throw new InvalidDataException("The metafile has too many records.");
            if ((records & 1023) == 0) cancellationToken.ThrowIfCancellationRequested();
            long words = ReadUInt32(data, offset);
            int function = ReadUInt16(data, offset + 4);
            if (words < 3 || words * 2 > data.Length - offset || function == 0) break;
            // A record too short for its parameters is skipped rather than read from the next record.
            bool complete = words * 2 - 6 >= WmfFixedParameterBytes(function);
            if (function == 0x020B && !hasOrigin && complete) {
                top = ReadInt16(data, offset + 6);
                left = ReadInt16(data, offset + 8);
                hasOrigin = true;
            } else if (function == 0x020C && !hasExtent && complete) {
                bottom = ReadInt16(data, offset + 6);
                right = ReadInt16(data, offset + 8);
                hasExtent = true;
            }
            offset += (int)(words * 2);
        }

        if (!hasExtent) return false;
        right += left;
        bottom += top;
        return true;
    }

    /// <summary>The WMF object table: a new object takes the lowest free index, and deleting one frees its index.</summary>
    private sealed class WmfObjectTable {
        private const int MaximumObjects = 65535;
        private readonly List<object?> _slots = new();
        private readonly SortedSet<int> _free = new();

        internal object? this[int index] => index >= 0 && index < _slots.Count ? _slots[index] : null;

        internal void Add(object value) {
            if (_free.Count > 0) {
                int index = _free.Min;
                _free.Remove(index);
                _slots[index] = value;
            } else if (_slots.Count < MaximumObjects) {
                _slots.Add(value);
            }
        }

        internal void Delete(int index) {
            if (index < 0 || index >= _slots.Count || _slots[index] == null) return;
            _slots[index] = null;
            _free.Add(index);
        }
    }

    /// <summary>The fixed parameter bytes a supported record reads before any variable-length payload.</summary>
    private static int WmfFixedParameterBytes(int function) => function switch {
        0x0102 or 0x0104 or 0x0106 or 0x012E or 0x0127 or 0x012D or 0x01F0 or 0x0324 or 0x0325 or 0x0538 or 0x0521 => 2,
        0x020B or 0x020C or 0x0209 or 0x0201 or 0x0214 or 0x0213 => 4,
        0x02FC => 6,
        0x041B or 0x0418 or 0x0416 or 0x0A32 => 8,
        0x02FA => 10,
        0x061C => 12,
        0x0940 => 16,
        0x0B41 => 20,
        0x0F43 => 22,
        _ => 0
    };

    private static void PlayWmfRecord(SvgCanvas canvas, WmfObjectTable objects, byte[] data, int offset, int size, int function) {
        DeviceContext state = canvas.State;
        int parameters = offset + 6;
        int end = offset + size;
        // A record shorter than its fixed parameters would read them from the record after it.
        if (end - parameters < WmfFixedParameterBytes(function)) return;
        switch (function) {
            case 0x020B: state.WindowOrigin = (ReadInt16(data, parameters + 2), ReadInt16(data, parameters)); break;
            case 0x020C: state.WindowExtent = (ReadInt16(data, parameters + 2), ReadInt16(data, parameters)); break;
            case 0x0102: state.BackgroundMode = ReadUInt16(data, parameters); break;
            case 0x0106: state.PolyFillMode = ReadUInt16(data, parameters); break;
            case 0x0104: state.ForegroundMix = ReadUInt16(data, parameters); break;
            case 0x012E: state.TextAlign = ReadUInt16(data, parameters); break;
            case 0x0209: state.TextColor = ReadInt32(data, parameters) & 0xFFFFFF; break;
            case 0x0201: state.BackgroundColor = ReadInt32(data, parameters) & 0xFFFFFF; break;
            case 0x001E: canvas.Save(); break;
            case 0x0127: canvas.Restore(ReadInt16(data, parameters)); break;
            case 0x02FA: { // CREATEPENINDIRECT
                int style = ReadUInt16(data, parameters);
                int width = ReadInt16(data, parameters + 2);
                objects.Add(new MetafilePen {
                    Style = style, Width = width, Cosmetic = width == 0, Color = ReadInt32(data, parameters + 6) & 0xFFFFFF
                });
                break;
            }
            case 0x02FC: { // CREATEBRUSHINDIRECT
                int style = ReadUInt16(data, parameters);
                objects.Add(new MetafileBrush { Color = ReadInt32(data, parameters + 2) & 0xFFFFFF, IsNull = style == 1 });
                break;
            }
            case 0x02FB: objects.Add(ReadWmfFont(data, parameters, end)); break;
            case 0x01F9: // CREATEPATTERNBRUSH
            case 0x0142: // DIBCREATEPATTERNBRUSH
                objects.Add(new MetafileBrush { Color = 0x808080 });
                break;
            case 0x00F7: // CREATEPALETTE
            case 0x06FF: // CREATEREGION
                objects.Add(new object());
                break;
            case 0x012D: {
                int index = ReadUInt16(data, parameters);
                switch (objects[index]) {
                    case MetafilePen pen: state.Pen = pen; break;
                    case MetafileBrush brush: state.Brush = brush; break;
                    case MetafileFont font: state.Font = font; break;
                }
                break;
            }
            case 0x01F0: {
                int index = ReadUInt16(data, parameters);
                objects.Delete(index);
                break;
            }
            case 0x0324: // POLYGON
            case 0x0325: { // POLYLINE
                int count = ReadInt16(data, parameters);
                List<(double X, double Y)> points = ReadWmfPoints(data, parameters + 2, count, end);
                bool polygon = function == 0x0324;
                DrawPath(canvas, PolyPath(canvas, points, close: polygon), fill: polygon, stroke: true);
                break;
            }
            case 0x0538: { // POLYPOLYGON
                int polygons = ReadUInt16(data, parameters);
                if (2L + polygons * 2L > end - parameters) break;
                int pointsOffset = parameters + 2 + polygons * 2;
                var path = new StringBuilder();
                for (int polygon = 0; polygon < polygons; polygon++) {
                    int count = ReadInt16(data, parameters + 2 + polygon * 2);
                    List<(double X, double Y)> points = ReadWmfPoints(data, pointsOffset, count, end);
                    path.Append(PolyPath(canvas, points, close: true));
                    pointsOffset += count * 4;
                }
                DrawPath(canvas, path.ToString(), fill: true, stroke: true);
                break;
            }
            case 0x041B: // RECTANGLE
            case 0x0418: { // ELLIPSE
                double bottom = ReadInt16(data, parameters), right = ReadInt16(data, parameters + 2);
                double top = ReadInt16(data, parameters + 4), left = ReadInt16(data, parameters + 6);
                string path = function == 0x041B
                    ? MappedRectanglePath(canvas, left, top, right, bottom)
                    : EllipsePath(canvas, left, top, right, bottom);
                DrawPath(canvas, path, fill: true, stroke: true);
                break;
            }
            case 0x061C: { // ROUNDRECT
                double height = ReadInt16(data, parameters), width = ReadInt16(data, parameters + 2);
                double bottom = ReadInt16(data, parameters + 4), right = ReadInt16(data, parameters + 6);
                double top = ReadInt16(data, parameters + 8), left = ReadInt16(data, parameters + 10);
                DrawPath(canvas, RoundRectanglePath(canvas, left, top, right, bottom, width, height), fill: true, stroke: true);
                break;
            }
            case 0x0214: state.Position = (ReadInt16(data, parameters + 2), ReadInt16(data, parameters)); break;
            case 0x0213: { // LINETO
                double x = ReadInt16(data, parameters + 2), y = ReadInt16(data, parameters);
                (double sx, double sy) = canvas.Map(state.Position.X, state.Position.Y);
                (double ex, double ey) = canvas.Map(x, y);
                DrawPath(canvas, "M" + Number(sx) + " " + Number(sy) + "L" + Number(ex) + " " + Number(ey), fill: false, stroke: true);
                state.Position = (x, y);
                break;
            }
            case 0x0416: { // INTERSECTCLIPRECT
                double bottom = ReadInt16(data, parameters), right = ReadInt16(data, parameters + 2);
                double top = ReadInt16(data, parameters + 4), left = ReadInt16(data, parameters + 6);
                canvas.IntersectClip(MappedRectanglePath(canvas, left, top, right, bottom), MappedAxisRectangle(canvas, left, top, right, bottom));
                break;
            }
            case 0x0A32: PlayWmfExtTextOut(canvas, data, parameters, end); break;
            case 0x0521: { // TEXTOUT
                int count = ReadInt16(data, parameters);
                if (count <= 0 || parameters + 2 + count > end) break;
                int positionOffset = parameters + 2 + (count + 1) / 2 * 2;
                if (positionOffset > end - 4) break;
                double y = ReadInt16(data, positionOffset), x = ReadInt16(data, positionOffset + 2);
                DrawText(canvas, x, y, DecodeAnsi(data, parameters + 2, count, state.Font.Charset), null);
                break;
            }
            case 0x0940: // DIBBITBLT
            case 0x0B41: // DIBSTRETCHBLT
            case 0x0F43: // STRETCHDIB
                PlayWmfBitmap(canvas, data, offset, size, function);
                break;
            case 0x0817: // ARC
            case 0x0830: // CHORD
            case 0x081A: // PIE
            case 0x041F: // SETPIXEL
            case 0x0419: // FLOODFILL
            case 0x0548: // EXTFLOODFILL
            case 0x0228: // FILLREGION
            case 0x0429: // FRAMEREGION
            case 0x012A: // INVERTREGION
            case 0x012B: // PAINTREGION
            case 0x061D: // PATBLT
            case 0x0922: // BITBLT
            case 0x0B23: // STRETCHBLT
            case 0x0D33: // SETDIBTODEV
                canvas.SkippedDrawing = true;
                break;
        }
    }

    private static List<(double X, double Y)> ReadWmfPoints(byte[] data, int offset, int count, int end) {
        if (count < 0 || (long)count * 4 > end - offset) throw new InvalidDataException("The metafile point list is longer than its record.");
        var points = new List<(double X, double Y)>(count);
        for (int index = 0; index < count; index++) points.Add((ReadInt16(data, offset + index * 4), ReadInt16(data, offset + index * 4 + 2)));
        return points;
    }

    private static MetafileFont ReadWmfFont(byte[] data, int offset, int end) {
        if (end - offset < 18) return new MetafileFont { Height = 12 };
        var font = new MetafileFont {
            Height = ReadInt16(data, offset),
            Width = ReadInt16(data, offset + 2),
            Escapement = ReadInt16(data, offset + 4),
            Weight = ReadInt16(data, offset + 8),
            Italic = data[offset + 10] != 0,
            Underline = data[offset + 11] != 0,
            StrikeOut = data[offset + 12] != 0,
            Charset = data[offset + 13]
        };
        int nameStart = offset + 18;
        int nameEnd = nameStart;
        while (nameEnd < end && nameEnd < nameStart + 32 && data[nameEnd] != 0) nameEnd++;
        font.FaceName = DecodeAnsi(data, nameStart, nameEnd - nameStart, 0).Trim();
        return font;
    }

    private static void PlayWmfExtTextOut(SvgCanvas canvas, byte[] data, int parameters, int end) {
        double y = ReadInt16(data, parameters), x = ReadInt16(data, parameters + 2);
        int count = ReadInt16(data, parameters + 4);
        int options = ReadUInt16(data, parameters + 6);
        int position = parameters + 8;
        (double Left, double Top, double Right, double Bottom)? clip = null;
        if ((options & 0x0006) != 0) {
            if (position > end - 8) return;
            double left = ReadInt16(data, position), top = ReadInt16(data, position + 2);
            double right = ReadInt16(data, position + 4), bottom = ReadInt16(data, position + 6);
            if (right > left && bottom > top) {
                if ((options & 0x0002) != 0) {
                    FillRectangle(canvas, MappedRectanglePath(canvas, left, top, right, bottom), canvas.State.BackgroundColor);
                }
                if ((options & 0x0004) != 0) clip = (left, top, right, bottom);
            }
            position += 8;
        }

        if (count <= 0 || position + count > end) return;
        string text = DecodeAnsi(data, position, count, canvas.State.Font.Charset);
        int advancesOffset = position + (count + 1) / 2 * 2;
        List<double>? advances = null;
        if (advancesOffset + count * 2 <= end) {
            advances = new List<double>(count);
            for (int index = 0; index < count; index++) advances.Add(ReadInt16(data, advancesOffset + index * 2));
        }
        DrawClippedText(canvas, x, y, text, advances, null, clip);
    }

    private static void PlayWmfBitmap(SvgCanvas canvas, byte[] data, int offset, int size, int function) {
        int parameters = offset + 6;
        bool hasBitmap = size / 2 != (function >> 8) + 3;
        uint operation = ReadUInt32(data, parameters);
        double x, y, width, height;
        int sourceX, sourceY, sourceWidth, sourceHeight, dib;
        switch (function) {
            case 0x0940 when !hasBitmap:
            case 0x0B41 when !hasBitmap: {
                int shift = function == 0x0B41 ? 4 : 0;
                height = ReadInt16(data, parameters + 10 + shift);
                width = ReadInt16(data, parameters + 12 + shift);
                y = ReadInt16(data, parameters + 14 + shift);
                x = ReadInt16(data, parameters + 16 + shift);
                int? color = operation switch {
                    0x00F00021 => canvas.State.Brush.IsNull ? null : canvas.State.Brush.Color,
                    0x00000042 => 0,
                    0x00FF0062 => 0xFFFFFF,
                    _ => null
                };
                if (color is int fill) FillRectangle(canvas, MappedRectanglePath(canvas, x, y, x + width, y + height), fill);
                return;
            }
            case 0x0940:
                sourceY = ReadInt16(data, parameters + 4);
                sourceX = ReadInt16(data, parameters + 6);
                height = ReadInt16(data, parameters + 8);
                width = ReadInt16(data, parameters + 10);
                y = ReadInt16(data, parameters + 12);
                x = ReadInt16(data, parameters + 14);
                sourceWidth = (int)width;
                sourceHeight = (int)height;
                dib = parameters + 16;
                break;
            case 0x0B41:
                sourceHeight = ReadInt16(data, parameters + 4);
                sourceWidth = ReadInt16(data, parameters + 6);
                sourceY = ReadInt16(data, parameters + 8);
                sourceX = ReadInt16(data, parameters + 10);
                height = ReadInt16(data, parameters + 12);
                width = ReadInt16(data, parameters + 14);
                y = ReadInt16(data, parameters + 16);
                x = ReadInt16(data, parameters + 18);
                dib = parameters + 20;
                break;
            default:
                if (ReadUInt16(data, parameters + 4) != 0) return;
                sourceHeight = ReadInt16(data, parameters + 6);
                sourceWidth = ReadInt16(data, parameters + 8);
                sourceY = ReadInt16(data, parameters + 10);
                sourceX = ReadInt16(data, parameters + 12);
                height = ReadInt16(data, parameters + 14);
                width = ReadInt16(data, parameters + 16);
                y = ReadInt16(data, parameters + 18);
                x = ReadInt16(data, parameters + 20);
                dib = parameters + 22;
                break;
        }

        if (operation != 0x00CC0020) return;
        int end = offset + size;
        if (dib > end - 12) return;
        int infoSize = DibInfoSize(data, dib);
        if (infoSize <= 0 || infoSize > end - dib) return;
        DrawBitmap(canvas, data, dib, infoSize, dib + infoSize, end - dib - infoSize, x, y, width, height,
            sourceX, sourceY, sourceWidth, sourceHeight);
    }

    /// <summary>The size of a packed DIB's header and colour table.</summary>
    private static int DibInfoSize(byte[] data, int offset) {
        int headerSize = ReadInt32(data, offset);
        if (headerSize == 12) {
            int coreBits = ReadUInt16(data, offset + 10);
            return 12 + (coreBits <= 8 ? (1 << coreBits) * 3 : 0);
        }
        if (headerSize < 40) return -1;
        int bitCount = ReadUInt16(data, offset + 14);
        int compression = ReadInt32(data, offset + 16);
        int used = ReadInt32(data, offset + 32);
        int colors = used > 0 ? used : bitCount <= 8 ? 1 << bitCount : 0;
        int masks = headerSize == 40 && compression is 3 or 6 ? (compression == 6 ? 16 : 12) : 0;
        if (colors < 0 || colors > 65536) return -1;
        return headerSize + masks + colors * 4;
    }
}
