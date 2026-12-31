using System.Text;
using System.Threading;

namespace OfficeIMO.Drawing;

internal static partial class OfficeMetafileSvgConverter {
    private const uint WmfPlaceableKey = 0x9AC6CDD7;

    private static string? ConvertWmf(byte[] data, int depth, WorkBudget? budget, out string? omitted, out PictureSize size, CancellationToken cancellationToken) {
        omitted = null;
        size = PictureSize.Default;
        bool placeable = ReadUInt32(data, 0) == WmfPlaceableKey;
        int header = placeable ? 22 : 0;
        double left, top, right, bottom, unitsPerInch;
        if (placeable) {
            left = ReadInt16(data, 6);
            top = ReadInt16(data, 8);
            right = ReadInt16(data, 10);
            bottom = ReadInt16(data, 12);
            unitsPerInch = ReadUInt16(data, 14);
        } else if (!TryFindWmfWindow(data, header, cancellationToken, out left, out top, out right, out bottom, out unitsPerInch)) {
            return null;
        }

        if (right < left) (left, right) = (right, left);
        if (bottom < top) (top, bottom) = (bottom, top);
        if (right - left <= 0 || bottom - top <= 0) return null;
        if (unitsPerInch <= 0) unitsPerInch = 1440;

        int headerWords = ReadUInt16(data, header + 2);
        SvgCanvas canvas = Play(null, out HashSet<int>? unmatched);
        if (unmatched != null) canvas = Play(unmatched, out _);
        omitted = canvas.Omitted;
        size = new PictureSize(canvas.OutputScale, canvas.Nesting);
        if (!canvas.HasContent) return null;
        return canvas.ToSvg((right - left) / unitsPerInch * 72D, (bottom - top) / unitsPerInch * 72D);

        SvgCanvas Play(HashSet<int>? leftOut, out HashSet<int>? open) {
            // Thin lines stay visible at 144 dots per inch, whatever unit the picture uses.
            var canvas = new SvgCanvas(1, 1, left, top, right - left, bottom - top, Math.Max(1D, unitsPerInch / 144D)) {
                Depth = depth, CancellationToken = cancellationToken, Budget = budget ?? new WorkBudget(), UnmatchedInversions = leftOut
            };
            DeviceContext state = canvas.State;
            // The picture frame is the viewport; records place their logical window onto it.
            state.MapMode = 8;
            state.ViewportOrigin = (left, top);
            state.ViewportExtent = (right - left, bottom - top);
            state.WindowOrigin = (left, top);
            state.WindowExtent = (right - left, bottom - top);
            var objects = new WmfObjectTable();

            int offset = header + headerWords * 2;
            while (offset <= data.Length - 6) {
                canvas.Budget.CountRecord(cancellationToken);
                long words = ReadUInt32(data, offset);
                int function = ReadUInt16(data, offset + 4);
                if (function == 0 || words < 3) break;
                if (words * 2 > data.Length - offset) {
                    canvas.Omit("records after the end of a truncated file");
                    break;
                }
                PlayWmfRecord(canvas, objects, data, offset, (int)(words * 2), function);
                offset += (int)(words * 2);
            }

            open = canvas.Finish();
            return canvas;
        }
    }

    /// <summary>The size in pixels at 96 dpi of a WMF without a placeable header, taken from its window or its shapes.</summary>
    internal static bool TryReadStandardWmfSize(byte[] data, out int width, out int height) {
        width = height = 0;
        try {
            if (!TryFindWmfWindow(data, 0, CancellationToken.None, out double left, out double top, out double right, out double bottom, out double unitsPerInch)) return false;
            width = (int)OfficeRounding.Round(Math.Abs(right - left) / unitsPerInch * 96D, 0);
            height = (int)OfficeRounding.Round(Math.Abs(bottom - top) / unitsPerInch * 96D, 0);
        } catch (InvalidDataException) {
            return false;
        }
        return width > 0 && height > 0;
    }

    private static bool TryFindWmfWindow(byte[] data, int header, CancellationToken cancellationToken,
        out double left, out double top, out double right, out double bottom, out double unitsPerInch) {
        unitsPerInch = 0;
        left = top = right = bottom = 0;
        bool hasExtent = false, drawnWithoutWindow = false;
        // Without a window the picture is as large as the shapes, bitmaps and fills in it.
        double areaLeft = double.MaxValue, areaTop = double.MaxValue, areaRight = double.MinValue, areaBottom = double.MinValue;
        int offset = header + ReadUInt16(data, header + 2) * 2;
        int records = 0;
        while (offset <= data.Length - 6) {
            // The scan reads the same records as playback, so it runs under the same limits.
            if (++records > MaximumRecordCount) throw new InvalidDataException("The metafile has too many records.");
            if ((records & 1023) == 0) cancellationToken.ThrowIfCancellationRequested();
            long words = ReadUInt32(data, offset);
            int function = ReadUInt16(data, offset + 4);
            if (words < 3 || words * 2 > data.Length - offset || function == 0) break;
            // A record too short for its parameters is skipped rather than read from the next record.
            bool complete = words * 2 - 6 >= WmfFixedParameterBytes(function);
            if (function == 0x020B && complete && !drawnWithoutWindow) {
                top = ReadInt16(data, offset + 6);
                left = ReadInt16(data, offset + 8);
            } else if (function == 0x020C && complete && !drawnWithoutWindow) {
                bottom = ReadInt16(data, offset + 6);
                right = ReadInt16(data, offset + 8);
                hasExtent = true;
            } else if (hasExtent && (IsWmfDrawing(function) || complete && function == 0x0412)) {
                // The last window set before anything is drawn is the picture. A scaled viewport places what follows into a part of it.
                break;
            } else if (complete && function is 0x041B or 0x0418 or 0x061C) {
                int corner = offset + (function == 0x061C ? 10 : 6);
                Include(ReadInt16(data, corner + 6), ReadInt16(data, corner + 4));
                Include(ReadInt16(data, corner + 2), ReadInt16(data, corner));
                drawnWithoutWindow = true;
            } else if (complete && function is 0x0324 or 0x0325) {
                int points = Math.Min(ReadInt16(data, offset + 6), (int)(words * 2 - 8) / 4);
                for (int index = 0; index < points; index++) {
                    Include(ReadInt16(data, offset + 8 + index * 4), ReadInt16(data, offset + 10 + index * 4));
                }
                drawnWithoutWindow = true;
            } else if (complete && WmfDestinationOffset(function, words) is int destination) {
                double height = ReadInt16(data, offset + 6 + destination), width = ReadInt16(data, offset + 8 + destination);
                double y = ReadInt16(data, offset + 10 + destination), x = ReadInt16(data, offset + 12 + destination);
                Include(x, y);
                Include(x + width, y + height);
                drawnWithoutWindow = true;
            }
            offset += (int)(words * 2);
        }

        if (!hasExtent) {
            if (areaRight <= areaLeft || areaBottom <= areaTop) return false;
            (left, top, right, bottom) = (areaLeft, areaTop, areaRight, areaBottom);
            unitsPerInch = 96;
            return true;
        }
        // The file names no unit. Small windows are in pixels; pictures in finer units have larger ones.
        unitsPerInch = Math.Max(Math.Abs(right), Math.Abs(bottom)) <= 1500 ? 96 : 1440;
        right += left;
        bottom += top;
        return true;

        void Include(double x, double y) {
            areaLeft = Math.Min(areaLeft, x);
            areaTop = Math.Min(areaTop, y);
            areaRight = Math.Max(areaRight, x);
            areaBottom = Math.Max(areaBottom, y);
        }
    }

    private static bool IsWmfDrawing(int function) => function is 0x0213 or 0x0324 or 0x0325 or 0x0538 or 0x0521 or 0x0A32
        or 0x0418 or 0x041B or 0x041F or 0x061C or 0x061D or 0x0817 or 0x0830 or 0x081A or 0x0940 or 0x0B41 or 0x0F43 or 0x0D33 or 0x0922 or 0x0B23
        or 0x012B or 0x0228;

    /// <summary>Where a bitmap or fill record keeps its destination: height, width, y and x.</summary>
    private static int? WmfDestinationOffset(int function, long words) => function switch {
        0x061D => 4,
        0x0940 or 0x0922 => words == 12 ? 10 : 8,
        0x0B41 or 0x0B23 => words == 14 ? 14 : 12,
        0x0F43 => 14,
        0x0D33 => 10,
        _ => null
    };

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
        0x0102 or 0x0104 or 0x0106 or 0x012E or 0x0127 or 0x012D or 0x01F0 or 0x0324 or 0x0325 or 0x0538 or 0x0521 or 0x012C or 0x012B or 0x012A or 0x0234 or 0x0139 => 2,
        0x020B or 0x020C or 0x0209 or 0x0201 or 0x0214 or 0x0213 or 0x020F or 0x0228 or 0x0142 or 0x00F7 or 0x0037 or 0x0436 => 4,
        0x02FC => 6,
        0x041B or 0x0418 or 0x0416 or 0x0415 or 0x0A32 or 0x0410 or 0x0412 or 0x041F => 8,
        0x02FA => 10,
        0x061C or 0x061D => 12,
        0x01F9 => 32,
        0x0940 or 0x0922 or 0x0817 or 0x0830 or 0x081A => 16,
        0x0D33 => 18,
        0x0B41 or 0x0B23 => 20,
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
            case 0x020F: // OFFSETWINDOWORG
                state.WindowOrigin = (state.WindowOrigin.X + ReadInt16(data, parameters + 2), state.WindowOrigin.Y + ReadInt16(data, parameters));
                break;
            case 0x0410: { // SCALEWINDOWEXT
                int yDenominator = ReadInt16(data, parameters), yNumerator = ReadInt16(data, parameters + 2);
                int xDenominator = ReadInt16(data, parameters + 4), xNumerator = ReadInt16(data, parameters + 6);
                if (yDenominator != 0 && yNumerator != 0 && xDenominator != 0 && xNumerator != 0) {
                    state.WindowExtent = (state.WindowExtent.X * xNumerator / xDenominator, state.WindowExtent.Y * yNumerator / yDenominator);
                }
                break;
            }
            case 0x0412: { // SCALEVIEWPORTEXT
                int yDenominator = ReadInt16(data, parameters), yNumerator = ReadInt16(data, parameters + 2);
                int xDenominator = ReadInt16(data, parameters + 4), xNumerator = ReadInt16(data, parameters + 6);
                if (yDenominator != 0 && yNumerator != 0 && xDenominator != 0 && xNumerator != 0) {
                    state.ViewportExtent = (state.ViewportExtent.X * xNumerator / xDenominator, state.ViewportExtent.Y * yNumerator / yDenominator);
                }
                break;
            }
            case 0x0102: state.BackgroundMode = ReadUInt16(data, parameters); break;
            case 0x0106: state.PolyFillMode = ReadUInt16(data, parameters); break;
            case 0x0104: state.ForegroundMix = ReadUInt16(data, parameters); break;
            case 0x012E: state.TextAlign = ReadUInt16(data, parameters); break;
            case 0x0209: state.TextColor = ReadColor(canvas, data, parameters); break;
            case 0x0201: state.BackgroundColor = ReadColor(canvas, data, parameters); break;
            case 0x001E: canvas.Save(); break;
            case 0x0127: canvas.Restore(ReadInt16(data, parameters)); break;
            case 0x02FA: { // CREATEPENINDIRECT
                int style = ReadUInt16(data, parameters);
                int width = ReadInt16(data, parameters + 2);
                objects.Add(new MetafilePen {
                    Style = style, Width = width, Cosmetic = width == 0, Color = ReadColor(canvas, data, parameters + 6)
                });
                break;
            }
            case 0x02FC: { // CREATEBRUSHINDIRECT
                int style = ReadUInt16(data, parameters);
                objects.Add(new MetafileBrush { Color = ReadColor(canvas, data, parameters + 2), IsNull = style == 1,
                    Hatch = style == 2 && parameters + 8 <= end ? ReadUInt16(data, parameters + 6) : -1 });
                break;
            }
            case 0x02FB: objects.Add(ReadWmfFont(data, parameters, end)); break;
            case 0x01F9: { // CREATEPATTERNBRUSH: a bitmap header, a pointer and 18 unused bytes before the rows
                BitmapSource pattern = ReadDeviceBitmap(canvas, data, parameters, parameters + 32, end);
                objects.Add(!pattern.IsValid ? new MetafileBrush { Color = 0x808080 } : ReadPatternBrush(canvas, pattern.Data, 0, pattern.InfoSize, pattern.BitsOffset,
                    pattern.BitsSize, pattern.Data.Length, deviceColors: data[parameters + 9] == 1));
                break;
            }
            case 0x0142: { // DIBCREATEPATTERNBRUSH
                int dib = parameters + 4, usage = ReadUInt16(data, parameters + 2), infoSize = dib <= end - 40 ? DibInfoSize(data, dib, end, usage) : -1;
                bool monochrome = infoSize >= 40 && ReadUInt16(data, parameters) == 3 && ReadUInt16(data, dib + 14) == 1;
                objects.Add(ReadPatternBrush(canvas, data, dib, infoSize, dib + infoSize, end - dib - infoSize, end, monochrome, monochrome ? 0 : usage));
                break;
            }
            case 0x00F7: objects.Add(ReadPalette(canvas, data, parameters + 4, ReadUInt16(data, parameters + 2), end)); break; // CREATEPALETTE
            case 0x0234: // SELECTPALETTE
                if (objects[ReadUInt16(data, parameters)] is MetafilePalette palette) state.Palette = palette;
                break;
            case 0x0037: // SETPALENTRIES
            case 0x0436: // ANIMATEPALETTE
                if (state.Palette != null) WritePaletteEntries(canvas, state.Palette, data, parameters + 4, ReadUInt16(data, parameters), ReadUInt16(data, parameters + 2), end);
                break;
            case 0x0139: // RESIZEPALETTE
                if (state.Palette != null) ResizePalette(canvas, state.Palette, ReadUInt16(data, parameters));
                break;
            case 0x06FF: objects.Add((object?)ReadWmfRegion(data, parameters, end) ?? new object()); break; // CREATEREGION
            case 0x012C: // SELECTCLIPREGION: the region replaces the clip, no region removes it
                if (objects[ReadUInt16(data, parameters)] is WmfRegion clip) canvas.SetClip(clip.Path(canvas), null, nested: false);
                else canvas.SetClip(null, null, nested: false);
                break;
            case 0x0228: // FILLREGION
            case 0x012B: { // PAINTREGION
                MetafileBrush? brush = function == 0x0228 ? objects[ReadUInt16(data, parameters + 2)] as MetafileBrush : state.Brush;
                if (brush != null && objects[ReadUInt16(data, parameters)] is WmfRegion region) FillPath(canvas, region.Path(canvas), brush);
                break;
            }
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
                DrawPath(canvas, "M" + Number(sx) + " " + Number(sy) + "L" + Number(ex) + " " + Number(ey), fill: false, stroke: true, line: true);
                state.Position = (x, y);
                break;
            }
            case 0x0416: { // INTERSECTCLIPRECT
                double bottom = ReadInt16(data, parameters), right = ReadInt16(data, parameters + 2);
                double top = ReadInt16(data, parameters + 4), left = ReadInt16(data, parameters + 6);
                canvas.IntersectClip(MappedRectanglePath(canvas, left, top, right, bottom), MappedAxisRectangle(canvas, left, top, right, bottom));
                break;
            }
            case 0x0415: { // EXCLUDECLIPRECT
                double bottom = ReadInt16(data, parameters), right = ReadInt16(data, parameters + 2);
                double top = ReadInt16(data, parameters + 4), left = ReadInt16(data, parameters + 6);
                canvas.ExcludeClip(MappedRectanglePath(canvas, left, top, right, bottom));
                break;
            }
            case 0x0817: // ARC
            case 0x0830: // CHORD
            case 0x081A: { // PIE
                double endY = ReadInt16(data, parameters), endX = ReadInt16(data, parameters + 2);
                double startY = ReadInt16(data, parameters + 4), startX = ReadInt16(data, parameters + 6);
                double bottom = ReadInt16(data, parameters + 8), right = ReadInt16(data, parameters + 10);
                double top = ReadInt16(data, parameters + 12), left = ReadInt16(data, parameters + 14);
                DrawArc(canvas, left, top, right, bottom, startX, startY, endX, endY,
                    function == 0x0817 ? ArcKind.Arc : function == 0x0830 ? ArcKind.Chord : ArcKind.Pie);
                break;
            }
            case 0x041F: { // SETPIXEL
                double y = ReadInt16(data, parameters + 4), x = ReadInt16(data, parameters + 6);
                FillRectangle(canvas, MappedRectanglePath(canvas, x, y, x + 1, y + 1), ReadColor(canvas, data, parameters));
                break;
            }
            case 0x061D: // PATBLT
                FillByOperation(canvas, ReadInt16(data, parameters + 10), ReadInt16(data, parameters + 8),
                    ReadInt16(data, parameters + 6), ReadInt16(data, parameters + 4), ReadUInt32(data, parameters));
                break;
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
            case 0x0D33: // SETDIBTODEV
            case 0x0922: // BITBLT
            case 0x0B23: // STRETCHBLT
                PlayWmfBitmap(canvas, data, offset, size, function);
                break;
            case 0x0419: // FLOODFILL
            case 0x0548: canvas.Omit("FLOODFILL"); break;
            case 0x0429: canvas.Omit("FRAMEREGION"); break;
            case 0x012A: // INVERTREGION
                if (objects[ReadUInt16(data, parameters)] is WmfRegion inverted) canvas.Invert("INVERTREGION", inverted.Path(canvas), new MetafileBrush { Color = 0xFFFFFF });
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
        int advancesOffset = position + (count + 1) / 2 * 2;
        List<double>? advances = null;
        if (advancesOffset + count * 2 <= end) {
            advances = new List<double>(count);
            for (int index = 0; index < count; index++) advances.Add(ReadInt16(data, advancesOffset + index * 2));
        }
        string text = DecodeAnsi(data, position, count, canvas.State.Font.Charset, advances);
        DrawClippedText(canvas, x, y, text, advances, null, clip);
    }

    private static void PlayWmfBitmap(SvgCanvas canvas, byte[] data, int offset, int size, int function) {
        int parameters = offset + 6, end = offset + size;
        bool stretched = function is 0x0B41 or 0x0B23;
        if (function is not (0x0F43 or 0x0D33) && size / 2 == (function >> 8) + 3) {
            // Without a bitmap the record is a fill, and a reserved word stands before the destination.
            int fill = parameters + (stretched ? 14 : 10);
            if (fill > end - 8) return;
            FillByOperation(canvas, ReadInt16(data, fill + 6), ReadInt16(data, fill + 4), ReadInt16(data, fill + 2), ReadInt16(data, fill), ReadUInt32(data, parameters));
            return;
        }
        int destination = parameters + WmfDestinationOffset(function, size / 2)!.Value, source = parameters + (function == 0x0F43 ? 6 : 4), dib = destination + 8;
        double height = ReadInt16(data, destination), width = ReadInt16(data, destination + 2);
        var placement = new BitmapPlacement(ReadInt16(data, destination + 6), ReadInt16(data, destination + 4), width, height);
        if (function == 0x0D33) {
            if (ReadUInt16(data, parameters + 4) != 0) {
                canvas.Omit("SETDIBTODEV");
                return;
            }
            source = parameters + 6;
            placement.Usage = ReadUInt16(data, parameters);
        } else {
            placement.Operation = ReadUInt32(data, parameters);
            if (function == 0x0F43) placement.Usage = ReadUInt16(data, parameters + 4);
        }
        bool sized = stretched || function == 0x0F43;
        placement.SourceHeight = sized ? ReadInt16(data, source) : (int)height;
        placement.SourceWidth = sized ? ReadInt16(data, source + 2) : (int)width;
        placement.SourceY = ReadInt16(data, source + (sized ? 4 : 0));
        placement.SourceX = ReadInt16(data, source + (sized ? 6 : 2));
        placement.FromBottom = function is 0x0F43 or 0x0D33;

        if (function is 0x0922 or 0x0B23) {
            DrawBitmap(canvas, dib <= end - 10 ? ReadDeviceBitmap(canvas, data, dib, dib + 10, end) : default, placement);
            return;
        }
        int infoSize = dib <= end - 12 ? DibInfoSize(data, dib, end, placement.Usage) : -1;
        bool inside = infoSize > 0 && infoSize <= end - dib;
        DrawBitmap(canvas, inside ? new BitmapSource(data, dib, infoSize, dib + infoSize, end - dib - infoSize) : default, placement);
    }

    /// <summary>A region as its rectangles.</summary>
    private sealed class WmfRegion {
        internal List<(double Left, double Top, double Right, double Bottom)> Rectangles { get; } = new();

        internal string Path(SvgCanvas canvas) => Rectangles.Count == 0 || !canvas.TryChargePoints(Rectangles.Count * 4L) ? "M0 0Z"
            : string.Concat(Rectangles.Select(area => MappedRectanglePath(canvas, area.Left, area.Top, area.Right, area.Bottom)));
    }

    private static WmfRegion? ReadWmfRegion(byte[] data, int offset, int end) {
        if (end - offset < 22) return null;
        var region = new WmfRegion();
        int scans = ReadInt16(data, offset + 10), position = offset + 22;
        for (int scan = 0; scan < scans && position <= end - 8; scan++) {
            int count = ReadUInt16(data, position), top = ReadInt16(data, position + 2), bottom = ReadInt16(data, position + 4);
            if (count * 2 > end - position - 8) return null;
            for (int index = 0; index + 1 < count; index += 2)
                region.Rectangles.Add((ReadInt16(data, position + 6 + index * 2), top, ReadInt16(data, position + 8 + index * 2), bottom));
            position += 8 + count * 2;
        }
        return region;
    }

    /// <summary>The size of a packed DIB's header and colour table.</summary>
    private static int DibInfoSize(byte[] data, int offset, int end, int usage) {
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
        if (usage == 2 && bitCount <= 8) return headerSize;
        int entrySize = usage == 1 && bitCount <= 8 ? 2 : 4;
        // Some writers store only the colours they use and still claim a full table. The size of the bits tells them apart.
        if (used == 0 && bitCount <= 8 && compression == 0 && headerSize == 40) {
            long bits = ((long)ReadInt32(data, offset + 4) * bitCount + 31) / 32 * 4 * Math.Abs((long)ReadInt32(data, offset + 8));
            long table = end - offset - headerSize - bits;
            if (bits > 0 && table >= entrySize && table < colors * entrySize) colors = (int)(table / entrySize);
        }
        return headerSize + masks + colors * entrySize;
    }
}
