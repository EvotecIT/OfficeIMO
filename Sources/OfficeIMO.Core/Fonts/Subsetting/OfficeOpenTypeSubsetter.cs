namespace OfficeIMO.Drawing;

/// <summary>
/// Reduces an OpenType font to the glyphs that some text needs, for output whose reader shapes the text again.
/// </summary>
/// <remarks>
/// Glyph ids stay the same and unused glyphs become empty. The substitution and positioning tables are copied, so a
/// browser shapes the text exactly as with the whole font.
/// </remarks>
internal sealed partial class OfficeOpenTypeSubsetter {
    private const int CffSignature = 0x4F54544F;
    // Signatures, tables for device sizes that browsers ignore, and tables that only unused glyphs or math layout need.
    private static readonly HashSet<string> DroppedTables = new HashSet<string>(StringComparer.Ordinal) {
        "DSIG", "hdmx", "VDMX", "LTSH", "PCLT", "JSTF", "MATH", "Zapf", "EBDT", "EBLC", "EBSC"
    };

    private readonly OfficeOpenTypeReader _reader;
    private readonly byte[] _data;
    private readonly HashSet<int> _glyphs = new HashSet<int> { 0 };
    private readonly CancellationToken _cancellationToken;
    // Bounds the work a damaged font can ask for.
    private long _remainingWork = 50_000_000;
    // Bytes that rebuilt tables take for data the font may name many times.
    private long _producedBytes;

    private OfficeOpenTypeSubsetter(OfficeOpenTypeReader reader, CancellationToken cancellationToken) {
        _reader = reader;
        _data = reader.Data;
        _cancellationToken = cancellationToken;
    }

    /// <summary>
    /// Returns the font reduced to <paramref name="text"/>. The font comes back whole when its licence forbids
    /// subsetting, when it is a collection, or when it cannot be reduced for any other reason.
    /// </summary>
    internal static byte[] Subset(byte[] font, OfficeFontSubsetText text, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(font);
        ArgumentNullException.ThrowIfNull(text);
        byte[] data = font;
        try {
            if (OfficeFontContainerDecoder.Detect(font) is OfficeFontContainerFormat.Woff or OfficeFontContainerFormat.Woff2 &&
                !OfficeFontContainerDecoder.TryDecodeToOpenType(font, out data, out _, out _)) return font;
            if (OfficeTrueTypeCollection.IsTrueTypeCollection(data) ||
                OfficeFontEmbeddingPermissions.TryRead(data) is not { NoSubsetting: false } ||
                OfficeOpenTypeReader.TryCreate(data) is not { } reader) return font;
            byte[]? subset = new OfficeOpenTypeSubsetter(reader, cancellationToken).Build(text);
            return subset != null && subset.Length < font.Length ? subset : font;
        } catch (Exception exception) when (exception is not (OperationCanceledException or OutOfMemoryException)) {
            // The whole font is always right, so a font that cannot be reduced never stops an export.
            return font;
        }
    }

    private byte[]? Build(OfficeFontSubsetText text) {
        bool substitutes = _reader.TryGetTable("GSUB", out _, out _);
        // Apple and Graphite fonts substitute glyphs through state machines, which some browsers prefer over GSUB.
        if (Has("morx") || Has("mort") || Has("Silf") || !HasReadableUnicodeCmap()) return null;

        HashSet<int> scalars = text.Expand(scalar => _reader.MapGlyph(scalar) != 0);
        var mappings = new SortedList<int, int>();
        foreach (int scalar in scalars.OrderBy(static scalar => scalar)) {
            int glyph = _reader.MapGlyph(scalar);
            if (glyph == 0) continue;
            mappings.Add(scalar, glyph);
            _glyphs.Add(glyph);
        }
        var sequences = new SortedDictionary<(int Selector, int Scalar), int>();
        foreach ((int scalar, int selector) in text.VariationSequences) {
            int glyph = _reader.MapVariationSequenceGlyph(scalar, selector);
            if (glyph == 0) continue;
            sequences[(selector, scalar)] = glyph;
            _glyphs.Add(glyph);
        }
        if (substitutes) AddSubstitutedGlyphs(text.UsesOptionalFeatures, scalars.Contains(0x2044));

        var tables = new SortedDictionary<string, byte[]>(StringComparer.Ordinal);
        foreach (string tag in _reader.TableTags) {
            if (!DroppedTables.Contains(tag)) tables[tag] = Table(tag);
        }
        SubsetColorTables(tables);
        bool cff = tables.ContainsKey("CFF ") || tables.ContainsKey("CFF2");
        if (tables.ContainsKey("glyf")) {
            if (!tables.ContainsKey("loca") || !tables.ContainsKey("head")) return null;
            SubsetGlyphOutlines(tables);
        }
        _cancellationToken.ThrowIfCancellationRequested();
        if (tables.TryGetValue("CFF ", out byte[]? outlines)) {
            tables["CFF "] = OfficeCffCidSubsetter.TryCreate(outlines, _glyphs.ToArray(), _reader.GlyphCount, keepGlyphIds: true)?.Data ?? outlines;
        }
        if (tables.ContainsKey("gvar")) tables["gvar"] = SubsetGlyphVariations(tables["gvar"]);
        tables["cmap"] = OfficeOpenTypeCmap.BuildUnicodeCmap(mappings, sequences);
        SubsetMetrics(tables, "hhea", "hmtx");
        SubsetMetrics(tables, "vhea", "vmtx");
        if (tables.TryGetValue("kern", out byte[]? kerning)) tables["kern"] = SubsetKerning(kerning);
        if (tables.TryGetValue("post", out byte[]? post) && post.Length >= 32) {
            // Format 3 has no glyph names.
            post = Slice(post, 0, 32);
            WriteUInt32(post, 0, 0x00030000);
            tables["post"] = post;
        }
        _cancellationToken.ThrowIfCancellationRequested();
        return OfficeTrueTypeFont.WriteFontFile(tables, cff ? CffSignature : 0x00010000);
    }

    // A map in another format, or for a symbol font, can reach glyphs that the shared reader does not see.
    private bool HasReadableUnicodeCmap() {
        byte[] cmap = Table("cmap");
        bool readable = false;
        for (int index = 0, count = UInt16(cmap, 2); index < count; index++) {
            int record = 4 + index * 8;
            if (!OfficeOpenTypeCmap.IsUnicodeEncoding(UInt16(cmap, record), UInt16(cmap, record + 2))) continue;
            int format = UInt16(cmap, Offset32(cmap, record + 4));
            if (format is not (4 or 12 or 14)) return false;
            readable |= format != 14;
        }
        return readable;
    }

    private void SubsetGlyphOutlines(SortedDictionary<string, byte[]> tables) {
        byte[] glyf = tables["glyf"], head = tables["head"];
        uint[] offsets = OfficeTrueTypeGlyphSubset.ReadLoca(tables["loca"], 0, _reader.GlyphCount, UInt16(head, 50) == 1);
        OfficeTrueTypeGlyphSubset.AddCompositeComponents(glyf, 0, offsets, _glyphs);
        tables["glyf"] = OfficeTrueTypeGlyphSubset.BuildGlyf(glyf, 0, offsets, _glyphs, out uint[] subsetOffsets);
        bool longFormat = tables["glyf"].Length / 2 > ushort.MaxValue;
        tables["loca"] = OfficeTrueTypeGlyphSubset.BuildLoca(subsetOffsets, longFormat);
        WriteUInt16(head, 50, longFormat ? 1 : 0);
    }

    private byte[] SubsetGlyphVariations(byte[] gvar) {
        int count = UInt16(gvar, 12);
        bool longFormat = (UInt16(gvar, 14) & 1) != 0;
        int start = Offset32(gvar, 16);
        int sharedTuples = Offset32(gvar, 8);
        int sharedLength = checked(UInt16(gvar, 4) * UInt16(gvar, 6) * 2);
        int Offset(int glyph) => longFormat ? Offset32(gvar, 20 + glyph * 4) : UInt16(gvar, 20 + glyph * 2) * 2;

        int offsetsEnd = checked(20 + (count + 1) * 4);
        using var output = new MemoryStream();
        output.Write(gvar, 0, 20);
        output.SetLength(offsetsEnd);
        output.Position = offsetsEnd;
        output.Write(gvar, sharedTuples, sharedLength);
        int dataStart = (int)output.Length;
        var offsets = new int[count + 1];
        for (int glyph = 0; glyph < count; glyph++) {
            if (_glyphs.Contains(glyph)) {
                int from = Offset(glyph);
                output.Write(gvar, checked(start + from), Offset(glyph + 1) - from);
                if ((output.Length & 1) != 0) output.WriteByte(0);
                EnsureNotLarger(output.Length - offsetsEnd - count, gvar);
            }
            offsets[glyph + 1] = (int)output.Length - dataStart;
        }
        byte[] result = output.ToArray();
        WriteUInt32(result, 8, offsetsEnd);
        WriteUInt16(result, 14, 1);
        WriteUInt32(result, 16, dataStart);
        for (int index = 0; index < offsets.Length; index++) WriteUInt32(result, 20 + index * 4, offsets[index]);
        return result;
    }

    // Glyphs after the last used one share its advance, and unused side bearings stay zero.
    private void SubsetMetrics(SortedDictionary<string, byte[]> tables, string headerTag, string metricsTag) {
        if (!tables.TryGetValue(headerTag, out byte[]? header) || !tables.TryGetValue(metricsTag, out byte[]? metrics)) return;
        int longMetrics = UInt16(header, 34);
        int kept = Math.Min(longMetrics, _glyphs.Max() + 1);
        if (kept == longMetrics) return;
        var result = new byte[checked(kept * 4 + (_reader.GlyphCount - kept) * 2)];
        Buffer.BlockCopy(metrics, 0, result, 0, kept * 4);
        tables[metricsTag] = result;
        WriteUInt16(header, 34, kept);
    }

    // Keeps the pairs of the plain table whose two glyphs are used. Other forms are copied.
    private byte[] SubsetKerning(byte[] kern) {
        if (UInt16(kern, 0) != 0) return kern;
        int count = UInt16(kern, 2);
        using var output = new MemoryStream();
        output.Write(kern, 0, 4);
        int table = 4;
        for (int index = 0; index < count; index++) {
            if (UInt16(kern, table) != 0 || kern[table + 4] != 0) return kern;
            int pairs = UInt16(kern, table + 6);
            var kept = new List<int>();
            for (int pair = 0; pair < pairs; pair++) {
                int record = table + 14 + pair * 6;
                if (_glyphs.Contains(UInt16(kern, record)) && _glyphs.Contains(UInt16(kern, record + 2))) kept.Add(record);
            }
            byte[] header = Slice(kern, table, 14);
            int power = 1, selector = 0;
            while (power * 2 <= kept.Count) {
                power *= 2;
                selector++;
            }
            WriteUInt16(header, 2, Math.Min(ushort.MaxValue, 14 + kept.Count * 6));
            WriteUInt16(header, 6, kept.Count);
            WriteUInt16(header, 8, kept.Count == 0 ? 0 : power * 6);
            WriteUInt16(header, 10, selector);
            WriteUInt16(header, 12, kept.Count == 0 ? 0 : (kept.Count - power) * 6);
            output.Write(header, 0, header.Length);
            foreach (int record in kept) output.Write(kern, record, 6);
            // The length field overflows in large tables, so the pair count gives the size.
            table = checked(table + 14 + pairs * 6);
        }
        return output.ToArray();
    }

    private bool Has(string tag) => _reader.TryGetTable(tag, out _, out _);

    private byte[] Table(string tag) => _reader.TryGetTable(tag, out int offset, out int length)
        ? Slice(_data, offset, length) : throw new InvalidDataException("The font has no " + tag + " table.");

    private void Work(int amount = 1) {
        _cancellationToken.ThrowIfCancellationRequested();
        if ((_remainingWork -= amount) < 0) throw new NotSupportedException("The font tables ask for too much work.");
    }

    // Stops before the memory is used, because only a smaller font is of use.
    private void Produce(int bytes) {
        if ((_producedBytes += bytes) > _data.Length) throw new NotSupportedException("The reduced font would be larger than the whole font.");
    }

    // Damaged offsets can name the same data many times.
    private static void EnsureNotLarger(long length, byte[] source) {
        if (length > source.Length) throw new InvalidDataException("A font table repeats its data.");
    }

    private static byte[] Slice(byte[] data, int offset, int length) {
        var result = new byte[length];
        Buffer.BlockCopy(data, offset, result, 0, length);
        return result;
    }

    private static int UInt16(byte[] data, int offset) => (data[offset] << 8) | data[offset + 1];

    private static int UInt24(byte[] data, int offset) => (data[offset] << 16) | UInt16(data, offset + 1);

    private static int Offset32(byte[] data, int offset) {
        int value = (UInt16(data, offset) << 16) | UInt16(data, offset + 2);
        return value >= 0 ? value : throw new InvalidDataException("A font table offset is too large.");
    }

    private static void WriteUInt16(byte[] data, int offset, int value) => OfficeTrueTypeFont.PutUInt16(data, offset, value);

    private static void WriteUInt32(byte[] data, int offset, int value) {
        WriteUInt16(data, offset, value >> 16);
        WriteUInt16(data, offset + 2, value);
    }
}
