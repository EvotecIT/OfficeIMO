using System.Collections.Concurrent;
using System.Runtime.CompilerServices;
using System.Security.Cryptography;
using System.Text;

namespace OfficeIMO.Drawing;

/// <summary>
/// Writes the selected instance of a variable font, or one face of a collection, as a standalone static font file.
/// </summary>
/// <remarks>
/// A variable instance starts without outlines, because evaluating every glyph of a large font for each size and weight
/// costs far more than the few glyphs a document paints. <see cref="BuildInstanceWithGlyphs"/> adds the requested ones.
/// </remarks>
public sealed partial class OfficeTrueTypeFont {
    /// <summary>Marks a file that has no outlines yet, and tells instances with equal metrics apart.</summary>
    internal const string InstanceIdentityTable = "oIMO";
    private const int MaximumInstanceGlyphPoints = 65_535;
    private static readonly ConditionalWeakTable<byte[], OfficeTrueTypeFont> StaticFontSources = new();
    private readonly object _staticDataSync = new();
    private readonly ConcurrentDictionary<int, InstanceGlyph?> _instanceGlyphs = new();
    private byte[]? _staticData;
    private bool _staticDataUnavailable;

    bool IOfficeGlyphRunFontProgram.TryGetStaticFontData(out byte[] data, OfficeTrueTypeVariations.WorkBudget? work, CancellationToken cancellationToken) {
        if (!_variationModel.IsVariable && _collectionIndex == null) {
            data = _data;
            return true;
        }
        lock (_staticDataSync) {
            if (_staticData == null && !_staticDataUnavailable) {
                try {
                    _staticData = _variationModel.IsVariable ? BuildInstance(null, work, cancellationToken) : CopyCollectionFace();
                    if (_variationModel.IsVariable) StaticFontSources.Add(_staticData, this);
                } catch (Exception exception) when (IsUnsupportedOutline(exception)) {
                    // A caller's remaining work allowance is local to this conversion.
                    _staticDataUnavailable = work == null;
                }
            }
            data = _staticData ?? Array.Empty<byte>();
            return _staticData != null;
        }
    }

    /// <summary>Finds the font that wrote this array as the file of a variable instance.</summary>
    internal static bool TryGetStaticFontSource(byte[] staticData, out OfficeTrueTypeFont? source) =>
        StaticFontSources.TryGetValue(staticData, out source);

    /// <summary>
    /// Tells whether <see cref="BuildInstanceWithGlyphs"/> can write this glyph. Expanded composites of a valid font can
    /// exceed the coordinates of a simple glyph.
    /// </summary>
    internal bool CanEmbedGlyph(int glyph, OfficeTrueTypeVariations.WorkBudget? work = null, CancellationToken cancellationToken = default) =>
        !_variationModel.IsVariable || GetInstanceGlyph(0, work, cancellationToken) != null && GetInstanceGlyph(glyph, work, cancellationToken) != null;

    private InstanceGlyph? GetInstanceGlyph(int glyph, OfficeTrueTypeVariations.WorkBudget? work = null, CancellationToken cancellationToken = default) {
        try {
            return _instanceGlyphs.GetOrAdd(glyph, id => EncodeInstanceGlyph((ushort)id, work, cancellationToken));
        } catch (Exception exception) when (IsUnsupportedOutline(exception)) {
            // An exhausted document budget must not disable the glyph for later documents.
            return null;
        }
    }

    private static bool IsUnsupportedOutline(Exception exception) => exception is InvalidDataException or OverflowException
        or ArgumentException or IndexOutOfRangeException or OfficeLimitExceededException;

    /// <summary>Writes the same file with the outlines of the requested glyphs.</summary>
    internal byte[] BuildInstanceWithGlyphs(IEnumerable<int> glyphIds) => BuildInstance(new SortedSet<int>(glyphIds) { 0 });

    private byte[] CopyCollectionFace() {
        var tables = new SortedDictionary<string, byte[]>(StringComparer.Ordinal);
        foreach (KeyValuePair<string, int> table in _fixedGlyphTables.Offsets) tables[table.Key] = CopyTable(table.Key);
        return WriteFontFile(tables);
    }

    private byte[] BuildInstance(SortedSet<int>? glyphIds, OfficeTrueTypeVariations.WorkBudget? work = null, CancellationToken cancellationToken = default) {
        work ??= _variations?.CreateWorkBudget();
        var tables = new SortedDictionary<string, byte[]>(StringComparer.Ordinal);
        foreach (string tag in new[] { "OS/2", "cmap", "head", "hhea", "maxp", "name", "post" }) {
            if (_fixedGlyphTables.Offsets.ContainsKey(tag)) tables[tag] = CopyTable(tag);
        }

        byte[] metrics = new byte[_numGlyphs * 4];
        for (int glyph = 0; glyph < _numGlyphs; glyph++) {
            if ((glyph & 255) == 0) cancellationToken.ThrowIfCancellationRequested();
            int advance = Math.Max(0, Math.Min(ushort.MaxValue,
                AdvanceWidth((ushort)glyph, work, cancellationToken)));
            PutUInt16(metrics, glyph * 4, advance);
        }

        var locations = new byte[(_numGlyphs + 1) * 4];
        int maximumPoints = 0, maximumContours = 0;
        using var outlines = new MemoryStream();
        for (int glyph = 0; glyph < _numGlyphs; glyph++) {
            if ((glyph & 255) == 0) cancellationToken.ThrowIfCancellationRequested();
            PutInt32(locations, glyph * 4, checked((int)outlines.Length));
            if (glyphIds?.Contains(glyph) != true) continue;
            InstanceGlyph outline = GetInstanceGlyph(glyph) ?? throw new InvalidDataException("A glyph of the variable font cannot be written as a simple glyph.");
            if (outline.Data.Length == 0) continue;
            // Renderers place an outline by its side bearing, so it must match the varied left edge.
            PutUInt16(metrics, glyph * 4 + 2, outline.XMin);
            outlines.Write(outline.Data, 0, outline.Data.Length);
            while (outlines.Length % 4 != 0) outlines.WriteByte(0);
            maximumPoints = Math.Max(maximumPoints, outline.PointCount);
            maximumContours = Math.Max(maximumContours, outline.ContourCount);
        }
        PutInt32(locations, _numGlyphs * 4, checked((int)outlines.Length));
        tables["glyf"] = outlines.ToArray();
        tables["loca"] = locations;
        tables["hmtx"] = metrics;

        PutUInt16(tables["head"], 50, 1);
        PutUInt16(tables["hhea"], 4, _ascender);
        PutUInt16(tables["hhea"], 6, _descender);
        PutUInt16(tables["hhea"], 8, _lineGap);
        PutUInt16(tables["hhea"], 34, _numGlyphs);
        byte[] profile = tables["maxp"];
        if (profile.Length >= 32) {
            // Composite glyphs and hinting programs are gone; only flattened outlines remain.
            Array.Clear(profile, 6, profile.Length - 6);
            PutUInt16(profile, 6, maximumPoints);
            PutUInt16(profile, 8, maximumContours);
            PutUInt16(profile, 14, 1);
        }
        if (tables.TryGetValue("OS/2", out byte[]? os2) && os2.Length >= 6
            && _variationModel.DesignCoordinates.TryGetValue("wght", out float weight) && weight >= 1F && weight <= 1000F) {
            PutUInt16(os2, 4, (int)Math.Round(weight));
        }
        if (glyphIds == null) tables[InstanceIdentityTable] = InstanceIdentity();
        return WriteFontFile(tables);
    }

    private byte[] InstanceIdentity() {
        using HashAlgorithm hash = SHA256.Create();
        byte[] coordinates = Encoding.UTF8.GetBytes(_variationModel.Identity);
        hash.TransformBlock(coordinates, 0, coordinates.Length, coordinates, 0);
        hash.TransformFinalBlock(_data, 0, _data.Length);
        return hash.Hash!;
    }

    private sealed class InstanceGlyph {
        internal InstanceGlyph(byte[] data, int xMin, int pointCount, int contourCount) {
            Data = data;
            XMin = xMin;
            PointCount = pointCount;
            ContourCount = contourCount;
        }

        internal byte[] Data { get; }
        internal int XMin { get; }
        internal int PointCount { get; }
        internal int ContourCount { get; }
    }

    private InstanceGlyph EncodeInstanceGlyph(ushort glyph, OfficeTrueTypeVariations.WorkBudget? work, CancellationToken cancellationToken) {
        var contours = new List<List<OfficePoint>>();
        int expanded = 0, visits = 0;
        ReadGlyphContoursCore(contours, glyph, new FontTransform(1D, 0D, 0D, 1D, 0D, 0D), 0, work ?? _variations?.CreateWorkBudget(),
            MaximumInstanceGlyphPoints, ref expanded, ref visits, cancellationToken, attachmentPoints: null, keepCurves: true);

        var xs = new List<int>();
        var ys = new List<int>();
        var onCurve = new List<bool>();
        var ends = new List<int>();
        foreach (List<OfficePoint> contour in contours) {
            AppendContourPoints(contour, xs, ys, onCurve);
            if (xs.Count > (ends.Count == 0 ? 0 : ends[ends.Count - 1] + 1)) ends.Add(xs.Count - 1);
        }
        int pointCount = xs.Count, contourCount = ends.Count;
        if (pointCount == 0) return new InstanceGlyph(Array.Empty<byte>(), 0, 0, 0);
        int xMin = xs.Min();

        using var output = new MemoryStream();
        void Write16(int value) {
            output.WriteByte(unchecked((byte)(value >> 8)));
            output.WriteByte(unchecked((byte)value));
        }
        Write16(contourCount);
        Write16(xMin);
        Write16(ys.Min());
        Write16(xs.Max());
        Write16(ys.Max());
        foreach (int end in ends) Write16(end);
        Write16(0);

        var flags = new byte[pointCount];
        for (int index = 0; index < pointCount; index++) {
            int flag = onCurve[index] ? 0x01 : 0;
            flag |= CoordinateFlag(Delta(xs, index), 0x02, 0x10);
            flag |= CoordinateFlag(Delta(ys, index), 0x04, 0x20);
            flags[index] = (byte)flag;
        }
        // Variable outlines keep overlapping parts, which some rasterizers fill evenly only when told so.
        flags[0] |= 0x40;
        for (int index = 0; index < pointCount;) {
            int repeat = 0;
            while (repeat < byte.MaxValue && index + repeat + 1 < pointCount && flags[index + repeat + 1] == flags[index]) repeat++;
            output.WriteByte(repeat > 0 ? (byte)(flags[index] | 0x08) : flags[index]);
            if (repeat > 0) output.WriteByte((byte)repeat);
            index += repeat + 1;
        }
        foreach (List<int> values in new[] { xs, ys }) {
            for (int index = 0; index < pointCount; index++) {
                int delta = Delta(values, index);
                if (delta == 0) continue;
                if (Math.Abs(delta) <= byte.MaxValue) output.WriteByte((byte)Math.Abs(delta));
                else Write16(checked((short)delta));
            }
        }
        return new InstanceGlyph(output.ToArray(), xMin, pointCount, contourCount);
    }

    private static int Delta(List<int> values, int index) => index == 0 ? values[0] : values[index] - values[index - 1];

    private static int CoordinateFlag(int delta, int shortFlag, int sameOrPositiveFlag) =>
        delta == 0 ? sameOrPositiveFlag
        : Math.Abs(delta) > byte.MaxValue ? 0
        : delta > 0 ? shortFlag | sameOrPositiveFlag : shortFlag;

    // The contour holds a start point, then a control and an end point for each segment. A line repeats its start as control.
    private static void AppendContourPoints(List<OfficePoint> contour, List<int> xs, List<int> ys, List<bool> onCurve) {
        var points = new List<(OfficePoint Point, bool OnCurve)> { (contour[0], true) };
        for (int index = 1; index + 1 < contour.Count; index += 2) {
            if (contour[index] != contour[index - 1]) points.Add((contour[index], false));
            points.Add((contour[index + 1], true));
        }
        if (points.Count > 1 && points[points.Count - 1].OnCurve && points[points.Count - 1].Point == points[0].Point)
            points.RemoveAt(points.Count - 1);
        for (int index = 0; index < points.Count; index++) {
            (OfficePoint point, bool on) = points[index];
            (OfficePoint before, bool beforeOn) = points[(index + points.Count - 1) % points.Count];
            (OfficePoint after, bool afterOn) = points[(index + 1) % points.Count];
            // A point halfway between two controls is implied by them.
            if (on && !beforeOn && !afterOn && Math.Abs(before.X + after.X - 2D * point.X) < 1E-6D
                && Math.Abs(before.Y + after.Y - 2D * point.Y) < 1E-6D) continue;
            xs.Add(checked((short)Math.Round(point.X)));
            ys.Add(checked((short)Math.Round(point.Y)));
            onCurve.Add(on);
        }
    }

    private static void AddCurveContour(List<GlyphPoint> source, List<List<OfficePoint>> contours,
        ref int expandedPointCount, int maximumPointCount) {
        if (source.Count < 2) return;
        var result = new List<OfficePoint>(source.Count * 2 + 1);
        GlyphPoint first = source[0], last = source[source.Count - 1];
        GlyphPoint current = first.OnCurve ? first : last.OnCurve ? last : Mid(last, first);
        AddBoundedOutlinePoint(result, current.Point, ref expandedPointCount, maximumPointCount);
        for (int index = first.OnCurve ? 1 : 0; index < source.Count;) {
            GlyphPoint point = source[index];
            GlyphPoint next = source[(index + 1) % source.Count];
            GlyphPoint control = point.OnCurve ? current : point;
            GlyphPoint end = point.OnCurve ? point : next.OnCurve ? next : Mid(point, next);
            AddBoundedOutlinePoint(result, control.Point, ref expandedPointCount, maximumPointCount);
            AddBoundedOutlinePoint(result, end.Point, ref expandedPointCount, maximumPointCount);
            current = end;
            index += !point.OnCurve && next.OnCurve ? 2 : 1;
        }
        contours.Add(result);
    }

    private byte[] CopyTable(string tag) {
        var copy = new byte[_fixedGlyphTables.Lengths[tag]];
        Buffer.BlockCopy(_data, _fixedGlyphTables.Offsets[tag], copy, 0, copy.Length);
        return copy;
    }

    internal static byte[] WriteFontFile(SortedDictionary<string, byte[]> tables, int signature = 0x00010000) {
        int offset = 12 + tables.Count * 16;
        int length = offset + tables.Values.Sum(table => (table.Length + 3) & ~3);
        var file = new byte[length];
        PutInt32(file, 0, signature);
        PutUInt16(file, 4, tables.Count);
        int powerOfTwo = 1, selector = 0;
        while (powerOfTwo * 2 <= tables.Count) {
            powerOfTwo *= 2;
            selector++;
        }
        PutUInt16(file, 6, powerOfTwo * 16);
        PutUInt16(file, 8, selector);
        PutUInt16(file, 10, (tables.Count - powerOfTwo) * 16);
        int adjustment = -1;
        int record = 12;
        foreach (KeyValuePair<string, byte[]> table in tables) {
            for (int index = 0; index < 4; index++) file[record + index] = (byte)table.Key[index];
            PutInt32(file, record + 8, offset);
            PutInt32(file, record + 12, table.Value.Length);
            Buffer.BlockCopy(table.Value, 0, file, offset, table.Value.Length);
            int paddedLength = (table.Value.Length + 3) & ~3;
            if (table.Key == "head" && table.Value.Length >= 12) {
                adjustment = offset + 8;
                PutInt32(file, adjustment, 0);
            }
            PutInt32(file, record + 4, unchecked((int)Checksum(file, offset, paddedLength)));
            offset += paddedLength;
            record += 16;
        }
        if (adjustment >= 0) PutInt32(file, adjustment, unchecked((int)(0xB1B0AFBAU - Checksum(file, 0, file.Length))));
        return file;
    }

    // Both the offset and the length are multiples of four.
    private static uint Checksum(byte[] data, int offset, int length) {
        uint sum = 0U;
        for (int end = offset + length; offset < end; offset += 4)
            sum = unchecked(sum + ((uint)data[offset] << 24 | (uint)data[offset + 1] << 16 | (uint)data[offset + 2] << 8 | data[offset + 3]));
        return sum;
    }

    internal static void PutUInt16(byte[] data, int offset, int value) {
        data[offset] = unchecked((byte)(value >> 8));
        data[offset + 1] = unchecked((byte)value);
    }

    private static void PutInt32(byte[] data, int offset, int value) {
        PutUInt16(data, offset, value >> 16);
        PutUInt16(data, offset + 2, value);
    }
}
