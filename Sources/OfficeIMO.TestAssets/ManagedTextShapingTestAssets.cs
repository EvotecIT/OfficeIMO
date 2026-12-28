using System.IO.Compression;
using OfficeIMO.Drawing;

namespace OfficeIMO.TestAssets;

internal static partial class ManagedTextShapingTestAssets {
    internal const string FamilyName = "OfficeIMO Shaping Test";

    internal static byte[] CreateFont(params int[] scalars) {
        if (scalars == null || scalars.Length == 0) throw new ArgumentException("At least one scalar is required.", nameof(scalars));
        return CreateFontFromCmap(CreateFormat12Cmap(scalars));
    }

    internal static byte[] CreateFontWithDistinctGlyphs(params int[] scalars) =>
        CreateFontWithDistinctGlyphs(false, scalars);

    internal static byte[] CreateFontWithDistinctGlyphs(bool blankSpace, params int[] scalars) {
        if (scalars == null || scalars.Length == 0) throw new ArgumentException("At least one scalar is required.", nameof(scalars));
        int[] ordered = new SortedSet<int>(blankSpace ? scalars.Concat(new[] { 32 }) : scalars).ToArray();
        return CreateFontFromCmap(CreateDistinctFormat12Cmap(ordered), glyphCount: ordered.Length + 1,
            blankGlyphIds: blankSpace ? new[] { Array.IndexOf(ordered, 32) + 1 } : null);
    }

    internal static byte[] CreateFontWithDistinctGlyphOutlines(int firstScalar, int secondScalar) {
        if (firstScalar >= secondScalar) throw new ArgumentException("Test glyph scalars must be in ascending order.", nameof(secondScalar));
        return CreateFontFromCmap(CreateDistinctFormat12Cmap(new[] { firstScalar, secondScalar }),
            glyphCount: 3, distinctSecondGlyph: true);
    }

    internal static byte[] CreateFontWithEmptyGlyphs(int glyphCount, params int[] scalars) =>
        CreateFontFromCmap(CreateFormat12Cmap(scalars), glyphCount: glyphCount, emptyGlyphs: true);

    /// <summary>Writes OS/2 subscript and superscript sizes and offsets, in font units, into a generated font.</summary>
    internal static byte[] WithScriptMetrics(byte[] font, short subscriptSize, short subscriptOffset, short superscriptSize, short superscriptOffset) {
        int tables = font[4] << 8 | font[5];
        for (int index = 0; index < tables; index++) {
            int record = 12 + index * 16;
            if (System.Text.Encoding.ASCII.GetString(font, record, 4) != "OS/2") continue;
            int os2 = font[record + 8] << 24 | font[record + 9] << 16 | font[record + 10] << 8 | font[record + 11];
            void Write(int offset, short value) { font[os2 + offset] = (byte)(value >> 8); font[os2 + offset + 1] = (byte)value; }
            Write(12, subscriptSize); Write(16, subscriptOffset); Write(20, superscriptSize); Write(24, superscriptOffset);
            return font;
        }
        throw new InvalidOperationException("The test font has no OS/2 table.");
    }

    internal static byte[] CreateFontWithLineBoxMetrics(short ascender, short descender, short lineGap,
        ushort windowsDescent, params int[] scalars) =>
        CreateFontWithLineBoxMetrics(new byte[78], ascender, descender, lineGap, windowsDescent, scalars);

    /// <summary>Writes the first PANOSE digits (family kind, serif style, weight, proportion) into the OS/2 table of a generated font.</summary>
    internal static byte[] WithPanose(byte[] font, params byte[] digits) {
        for (int record = 12; record < 12 + ((font[4] << 8) | font[5]) * 16; record += 16) {
            if (System.Text.Encoding.ASCII.GetString(font, record, 4) != "OS/2") continue;
            int table = (font[record + 8] << 24) | (font[record + 9] << 16) | (font[record + 10] << 8) | font[record + 11];
            digits.CopyTo(font, table + 32);
            return font;
        }
        throw new InvalidOperationException("The test font has no OS/2 table.");
    }

    /// <summary>The same font, whose OS/2 table also declares the Japanese code page.</summary>
    internal static byte[] CreateEastAsianFontWithLineBoxMetrics(short ascender, short descender, short lineGap,
        ushort windowsDescent, params int[] scalars) =>
        CreateFontWithCodePages(0x00020000, ascender, descender, lineGap, windowsDescent, scalars);

    /// <summary>The same font, whose OS/2 table declares the given code pages.</summary>
    internal static byte[] CreateFontWithCodePages(int codePages, short ascender, short descender, short lineGap,
        ushort windowsDescent, params int[] scalars) {
        var os2 = new byte[86];
        WriteUInt16(os2, 0, 1);
        WriteUInt16(os2, 78, (ushort)(codePages >> 16));
        WriteUInt16(os2, 80, (ushort)codePages);
        return CreateFontWithLineBoxMetrics(os2, ascender, descender, lineGap, windowsDescent, scalars);
    }

    private static byte[] CreateFontWithLineBoxMetrics(byte[] os2, short ascender, short descender, short lineGap,
        ushort windowsDescent, int[] scalars) {
        int[] ordered = new SortedSet<int>(scalars).ToArray();
        WriteUInt16(os2, 4, 400);
        WriteUInt16(os2, 74, checked((ushort)Math.Max(0, (int)ascender)));
        WriteUInt16(os2, 76, windowsDescent);
        byte[] font = CreateFontFromCmap(CreateDistinctFormat12Cmap(ordered), glyphCount: ordered.Length + 1, os2: os2);
        int count = ReadUInt16(font, 4);
        for (int index = 0; index < count; index++) {
            int record = 12 + index * 16;
            if (ReadUInt32(font, record) != 0x68686561) continue;
            int offset = checked((int)ReadUInt32(font, record + 8));
            WriteUInt16(font, offset + 4, unchecked((ushort)ascender));
            WriteUInt16(font, offset + 6, unchecked((ushort)descender));
            WriteUInt16(font, offset + 8, unchecked((ushort)lineGap));
            return font;
        }
        throw new InvalidOperationException("The test font is missing its horizontal metrics.");
    }

    internal static byte[] CreateFontWithInkedNotdef() =>
        CreateFontFromCmap(CreateFormat12Cmap(new[] { (int)'A' }), inkedNotdef: true);

    internal static byte[] CreateFontWithKerning(int leftScalar, int rightScalar, short adjustment, bool includeSpace = false, bool reciprocal = false) {
        if (leftScalar == rightScalar)
            return CreateFontFromCmap(CreateFormat12Cmap(leftScalar, 1, 32, 2), glyphCount: 3, kern: CreateKernTable(1, 1, adjustment));
        return CreateFontFromCmap(
            CreateFormat12Cmap(leftScalar, 1, rightScalar, 2, includeSpace ? 32 : null, 3),
            glyphCount: includeSpace ? 4 : 3,
            kern: CreateKernTable(1, 2, adjustment, reciprocal));
    }

    internal static byte[] CreateFontWithLigature(int firstScalar, int secondScalar, string featureTag = "liga", string? scriptTag = null, ushort lookupFlags = 0, bool blankSpace = false, ushort subtableFormat = 1) {
        if (firstScalar == secondScalar) throw new ArgumentException("Ligature test scalars must be distinct.", nameof(secondScalar));
        return CreateFontFromCmap(
            CreateFormat12Cmap(firstScalar, 1, secondScalar, 2, 32, 4),
            glyphCount: 5,
            gsub: CreateLigatureGsub(featureTag, 1, 2, 3, scriptTag, lookupFlags, subtableFormat),
            blankGlyphIds: blankSpace ? new[] { 4 } : null);
    }

    internal static byte[] CreateFontWithSelfReferentialLigature(int firstScalar, int secondScalar, bool includeSpace = false) {
        if (firstScalar == secondScalar) throw new ArgumentException("Ligature test scalars must be distinct.", nameof(secondScalar));
        return CreateFontFromCmap(
            CreateFormat12Cmap(firstScalar, 1, secondScalar, 2, includeSpace ? 32 : null, 2),
            glyphCount: 3,
            gsub: CreateLigatureGsub("liga", 1, 2, 1));
    }

    internal static byte[] CreateColorFontWithOverlappingLayerRanges() {
        const int baseGlyphCount = 200;
        const int layerCount = 4096;
        var colr = new byte[14 + baseGlyphCount * 6 + layerCount * 4];
        WriteUInt16(colr, 0, 0);
        WriteUInt16(colr, 2, baseGlyphCount);
        WriteUInt32(colr, 4, 14);
        WriteUInt32(colr, 8, (uint)(14 + baseGlyphCount * 6));
        WriteUInt16(colr, 12, layerCount);
        for (int index = 0; index < baseGlyphCount; index++) {
            int offset = 14 + index * 6;
            WriteUInt16(colr, offset, (ushort)(index + 1));
            WriteUInt16(colr, offset + 2, 0);
            WriteUInt16(colr, offset + 4, layerCount);
        }
        for (int index = 0; index < layerCount; index++) {
            int offset = 14 + baseGlyphCount * 6 + index * 4;
            WriteUInt16(colr, offset, 1);
            WriteUInt16(colr, offset + 2, 0);
        }
        return CreateFontFromCmap(CreateFormat12Cmap(new[] { (int)'A' }),
            glyphCount: baseGlyphCount + 1, colr: colr, cpal: CreateCpalV1());
    }

    /// <param name="withOs2">Adds an OS/2 table, so script metrics can be written with <see cref="WithScriptMetrics"/>.</param>
    internal static byte[] CreateFontWithPairPositioning(int firstScalar, int secondScalar, bool includeSpace = false, bool withOs2 = false) {
        if (firstScalar == secondScalar) throw new ArgumentException("Positioning test scalars must be distinct.", nameof(secondScalar));
        byte[]? os2 = null;
        if (withOs2) {
            os2 = new byte[78];
            WriteUInt16(os2, 4, 400);
            WriteUInt16(os2, 74, 800);
            WriteUInt16(os2, 76, 200);
        }
        return CreateFontFromCmap(
            CreateFormat12Cmap(firstScalar, 1, secondScalar, 2, includeSpace ? 32 : null, 3),
            glyphCount: includeSpace ? 4 : 3,
            gpos: CreatePairPositioningGpos(), os2: os2);
    }

    internal static byte[] CreateFontWithMultipleSubstitution(int scalar, string? scriptTag = null, string featureTag = "ccmp") =>
        CreateFontFromCmap(scalar == 32 ? CreateFormat12Cmap(new[] { scalar }) : CreateFormat12Cmap(scalar, 1, 32, 2), glyphCount: 5, gsub: CreateMultipleGsub(scriptTag: scriptTag, featureTag: featureTag));

    internal static byte[] CreateFontWithSelfReferentialMultipleSubstitution(int scalar) =>
        CreateFontFromCmap(CreateFormat12Cmap(new[] { scalar }), glyphCount: 5, gsub: CreateMultipleGsub(2, 1));

    internal static byte[] CreateFontWithComposedMultipleLigature(int secondScalar, bool continuationOnly) {
        var gsub = new byte[116];
        WriteUInt32(gsub, 0, 0x00010000);
        WriteUInt16(gsub, 4, 10); WriteUInt16(gsub, 6, 30); WriteUInt16(gsub, 8, 46);
        WriteUInt16(gsub, 10, 1); WriteTag(gsub, 12, "latn"); WriteUInt16(gsub, 16, 8);
        WriteUInt16(gsub, 18, 4); WriteUInt16(gsub, 24, 0xFFFF); WriteUInt16(gsub, 26, 1);
        WriteUInt16(gsub, 30, 1); WriteTag(gsub, 32, "liga"); WriteUInt16(gsub, 36, 8);
        WriteUInt16(gsub, 40, 2); WriteUInt16(gsub, 44, 1);
        WriteUInt16(gsub, 46, 2); WriteUInt16(gsub, 48, 6); WriteUInt16(gsub, 50, 38);
        Array.Copy(CreateMultipleGsub(), 30, gsub, 52, 30);
        WriteUInt16(gsub, 76, 3); WriteUInt16(gsub, 78, 3); WriteUInt16(gsub, 80, 4); WriteUInt16(gsub, 82, 5);
        Array.Copy(CreateLigatureGsub("liga", continuationOnly ? (ushort)4 : (ushort)5, continuationOnly ? (ushort)5 : (ushort)2, 6), 30, gsub, 84, 32);
        return CreateFontFromCmap(secondScalar == 32 ? CreateFormat12Cmap('A', 1, 32, 2) : CreateFormat12Cmap('A', 1, secondScalar, 2, 32, 2), glyphCount: 7, gsub: gsub);
    }

    internal static byte[] CreateFontWithContextualSubstitution(int firstScalar, int secondScalar) =>
        CreateFontFromCmap(
            CreateFormat12Cmap(firstScalar, 1, secondScalar, 2),
            glyphCount: 4,
            gsub: CreateContextualGsub());

    internal static byte[] CreateFontWithUnsupportedNestedContextualLookupFlags(int firstScalar, int secondScalar) =>
        CreateFontFromCmap(
            CreateFormat12Cmap(firstScalar, 1, secondScalar, 2),
            glyphCount: 4,
            gsub: CreateContextualGsub(nestedLookupFlags: 0x0008));

    internal static byte[] CreateFontWithUnsupportedNestedReverseContextualLookup(int firstScalar, int secondScalar) =>
        CreateFontFromCmap(
            CreateFormat12Cmap(firstScalar, 1, secondScalar, 2),
            glyphCount: 4,
            gsub: CreateContextualGsub(nestedLookupType: 8));

    internal static byte[] CreateColorFont(int scalar, int baseGlyphHeight = 700) {
        return CreateFontFromCmap(
            CreateFormat12Cmap(new[] { scalar }),
            glyphCount: 4,
            distinctSecondGlyph: true,
            colr: CreateColrV0(),
            cpal: CreateCpalV1(),
            baseGlyphHeight: baseGlyphHeight);
    }

    /// <summary>A COLR v1 base glyph: glyph 2 in solid palette red, then glyph 3 moved up with a gradient from red at its left edge to blue at x = 500.</summary>
    internal static byte[] CreateColrV1Font(int scalar, bool withOs2 = false, bool repeatsRadially = false, bool shrinks = false,
        bool variable = false) {
        byte[]? os2 = null;
        if (withOs2) {
            os2 = new byte[78];
            WriteUInt16(os2, 4, 400);
            WriteUInt16(os2, 74, 800);
            WriteUInt16(os2, 76, 200);
        }
        var table = new byte[117];
        WriteUInt16(table, 0, 1);
        WriteUInt32(table, 14, 34); // BaseGlyphList
        WriteUInt32(table, 18, 44); // LayerList
        WriteUInt32(table, 34, 1);
        WriteUInt16(table, 38, 1);
        WriteUInt32(table, 40, 22); // PaintColrLayers at 56
        WriteUInt32(table, 44, 2);
        WriteUInt32(table, 48, 18); // layer 0 at 62
        WriteUInt32(table, 52, 29); // layer 1 at 73
        table[56] = 1;
        table[57] = 2;
        WritePaintGlyph(table, 62, 6, 2);
        table[68] = 2; // PaintSolid
        WriteUInt16(table, 71, 0x4000);
        table[73] = 14; // PaintTranslate
        table[76] = 7;
        WriteUInt16(table, 79, 100);
        WritePaintGlyph(table, 80, 6, 3);
        table[86] = 4; // PaintLinearGradient
        table[89] = 16;
        WriteUInt16(table, 94, 500); // x1
        WriteUInt16(table, 100, 500); // y2
        WriteUInt16(table, 103, 2); // ColorLine stops
        WriteUInt16(table, 109, 0x4000);
        WriteUInt16(table, 111, 0x4000);
        WriteUInt16(table, 113, 1);
        WriteUInt16(table, 115, 0x4000);
        if (repeatsRadially) {
            // PaintRadialGradient from radius 0 to 400 around the origin, with stops from -0.5 to 0.5, so it starts at radius -200.
            table[86] = 6;
            WriteUInt16(table, 94, 0);
            WriteUInt16(table, 100, 400);
            table[102] = 1;
            WriteUInt16(table, 105, 0xE000);
            WriteUInt16(table, 111, 0x2000);
            if (shrinks) {
                // From radius 800 to 0, with stops from 1.25 to 1.75, so both ends lie below zero: radius -200 and -600.
                WriteUInt16(table, 94, 800);
                WriteUInt16(table, 100, 0);
                WriteUInt16(table, 105, 0x5000);
                WriteUInt16(table, 111, 0x7000);
            }
        }
        if (variable) {
            // PaintVarLinearGradient: a variation index follows the points and every stop.
            Array.Resize(ref table, 129);
            table[86] = 5;
            table[89] = 20;
            Array.Clear(table, 102, 27);
            WriteUInt16(table, 107, 2);
            WriteUInt16(table, 113, 0x4000);
            WriteUInt16(table, 119, 0x4000);
            WriteUInt16(table, 121, 1);
            WriteUInt16(table, 123, 0x4000);
        }
        return CreateFontFromCmap(
            CreateFormat12Cmap(new[] { scalar }),
            glyphCount: 4,
            distinctSecondGlyph: true,
            colr: table,
            cpal: CreateCpalV1(), os2: os2,
            additionalTables: variable ? new[] { ("fvar", CreateWeightAxisFvar()) } : null);
    }

    private static byte[] CreateWeightAxisFvar() {
        var fvar = new byte[36];
        WriteUInt16(fvar, 0, 1);
        WriteUInt16(fvar, 4, 16);
        WriteUInt16(fvar, 6, 2);
        WriteUInt16(fvar, 8, 1);
        WriteUInt16(fvar, 10, 20);
        WriteUInt16(fvar, 14, 8);
        WriteTag(fvar, 16, "wght");
        WriteUInt32(fvar, 20, 100U << 16);
        WriteUInt32(fvar, 24, 400U << 16);
        WriteUInt32(fvar, 28, 900U << 16);
        WriteUInt16(fvar, 34, 256);
        return fvar;
    }

    private static void WritePaintGlyph(byte[] table, int offset, int childOffset, int glyphId) {
        table[offset] = 10;
        table[offset + 3] = checked((byte)childOffset);
        WriteUInt16(table, offset + 4, checked((ushort)glyphId));
    }

    /// <summary>A mapped glyph whose only artwork is a bitmap strike, as in CBDT and sbix emoji fonts.</summary>
    internal static byte[] CreateBitmapOnlyColorFont(int scalar) => CreateFontFromCmap(
        CreateFormat12Cmap(new[] { scalar }),
        glyphCount: 2,
        blankGlyphIds: new[] { 1 },
        additionalTables: new[] { ("CBDT", new byte[8]) });

    internal static byte[] CreateColorLigatureFont(int firstScalar, int secondScalar, string featureTag = "liga") {
        byte[] colr = CreateColrV0();
        WriteUInt16(colr, 14, 3);
        WriteUInt16(colr, 20, 1);
        WriteUInt16(colr, 24, 2);
        return CreateFontFromCmap(
            CreateFormat12Cmap(firstScalar, 1, secondScalar, 2, 32, 4),
            glyphCount: 5,
            distinctSecondGlyph: true,
            gsub: CreateLigatureGsub(featureTag, 1, 2, 3),
            colr: colr,
            cpal: CreateCpalV1());
    }

    internal static byte[] CreateFontWithUnicodeCmapFallback(int bmpScalar, int supplementalScalar) {
        if (bmpScalar < 0 || bmpScalar > 0xFFFF) throw new ArgumentOutOfRangeException(nameof(bmpScalar));
        if (supplementalScalar <= 0xFFFF || supplementalScalar > 0x10FFFF) {
            throw new ArgumentOutOfRangeException(nameof(supplementalScalar));
        }
        return CreateFontFromCmap(
            CreateUnicodeCmapWithFallback(bmpScalar, supplementalScalar),
            includeTrailingMetric: true);
    }

    internal static byte[] CreateFontWithConflictingUnicodeCmapFallback(int bmpScalar, int supplementalScalar) {
        if (bmpScalar < 0 || bmpScalar > 0xFFFF) throw new ArgumentOutOfRangeException(nameof(bmpScalar));
        if (supplementalScalar <= 0xFFFF || supplementalScalar > 0x10FFFF) {
            throw new ArgumentOutOfRangeException(nameof(supplementalScalar));
        }
        return CreateFontFromCmap(
            CreateConflictingUnicodeCmapFallback(bmpScalar, supplementalScalar),
            glyphCount: 3);
    }

    internal static byte[] CreateFontWithVariationSequence(int scalar, int variationSelector) {
        if (scalar < 0 || scalar > 0x10FFFF) throw new ArgumentOutOfRangeException(nameof(scalar));
        if (variationSelector < 0xFE00 || variationSelector > 0xFE0F) {
            throw new ArgumentOutOfRangeException(nameof(variationSelector));
        }
        return CreateFontFromCmap(CreateUnicodeCmapWithVariationSequence(
            scalar,
            variationSelector,
            nonDefaultGlyph: null,
            variationPlatform: 0,
            variationEncoding: 5));
    }

    /// <summary>Maps <paramref name="scalar"/> to glyph 1 and its variation sequence to the distinct glyph 2; a blank space is glyph 3.</summary>
    internal static byte[] CreateFontWithNonDefaultVariationSequence(int scalar, int variationSelector, bool blankSpace = false) {
        if (scalar < 0 || scalar > 0x10FFFF || blankSpace && scalar <= 0x20) throw new ArgumentOutOfRangeException(nameof(scalar));
        if (variationSelector < 0xFE00 || variationSelector > 0xFE0F) {
            throw new ArgumentOutOfRangeException(nameof(variationSelector));
        }
        return CreateFontFromCmap(
            CreateUnicodeCmapWithVariationSequence(
                scalar,
                variationSelector,
                nonDefaultGlyph: 2,
                variationPlatform: 0,
                variationEncoding: 5,
                spaceGlyph: blankSpace ? 3 : null),
            glyphCount: blankSpace ? 4 : 3,
            distinctSecondGlyph: true,
            blankGlyphIds: blankSpace ? new[] { 3 } : null);
    }

    internal static byte[] CreateFontWithMistypedVariationSequenceRecord(int scalar, int variationSelector) =>
        CreateFontFromCmap(CreateUnicodeCmapWithVariationSequence(
            scalar,
            variationSelector,
            nonDefaultGlyph: null,
            variationPlatform: 3,
            variationEncoding: 10));

    internal static byte[] CreateFontWithLargeNonDefaultVariationSequence(int scalar, int variationSelector) {
        const int mappingCount = 4097;
        if (scalar < mappingCount - 1) throw new ArgumentOutOfRangeException(nameof(scalar));
        return CreateFontFromCmap(
            CreateUnicodeCmapWithVariationSequence(
                scalar,
                variationSelector,
                nonDefaultGlyph: 2,
                variationPlatform: 0,
                variationEncoding: 5,
                nonDefaultMappingCount: mappingCount),
            glyphCount: 3,
            distinctSecondGlyph: true);
    }

    internal static byte[] CreateFontWithTallGlyph(int scalar, int height) =>
        CreateFontFromCmap(CreateFormat12Cmap(new[] { scalar }), baseGlyphHeight: height);

    internal static byte[] CreateFontWithVerticalMetrics(int scalar, int ascender, int descender, int glyphHeight) =>
        CreateFontFromCmap(CreateFormat12Cmap(new[] { scalar }), baseGlyphHeight: glyphHeight,
            ascender: ascender, descender: descender);

    private static byte[] CreateFontFromCmap(
        byte[] cmap,
        bool includeTrailingMetric = false,
        int glyphCount = 2,
        byte[]? kern = null,
        byte[]? gsub = null,
        byte[]? gpos = null,
        bool distinctSecondGlyph = false,
        byte[]? colr = null,
        byte[]? cpal = null,
        int baseGlyphHeight = 700,
        int ascender = 800,
        int descender = -200,
        bool inkedNotdef = false,
        bool emptyGlyphs = false,
        byte[]? tracking = null,
        byte[]? math = null,
        byte[]? os2 = null,
        IReadOnlyDictionary<int, int>? glyphHeights = null,
        IReadOnlyDictionary<int, int>? glyphBottoms = null,
        IReadOnlyDictionary<int, int>? glyphWidths = null,
        IReadOnlyDictionary<int, int>? glyphLefts = null, byte[]? vdmx = null,
        IReadOnlyList<(string Tag, byte[] Data)>? additionalTables = null,
        IReadOnlyDictionary<int, ushort>? glyphAdvances = null,
        IReadOnlyCollection<int>? blankGlyphIds = null, bool strictHeaders = false) {
        // A zero-contour glyph still carries its header and empty instruction stream.
        // Keep the glyf table present so both drawing and PDF readers can admit the fixture.
        byte[] glyph = emptyGlyphs ? new byte[12] : CreateVisibleGlyph(400);
        var glyf = new byte[(glyphCount - (inkedNotdef ? 0 : 1)) * glyph.Length];
        var loca = new byte[(glyphCount + 1) * 2];
        var hmtx = new byte[4 + (glyphCount - 1) * 2];
        Array.Copy(new byte[] { 0x01, 0xF4, 0x00, 0x00 }, hmtx, 4);
        for (int glyphIndex = inkedNotdef ? 0 : 1; glyphIndex < glyphCount; glyphIndex++) {
            byte[] currentGlyph = distinctSecondGlyph && glyphIndex == 2 ? CreateVisibleGlyph(600) : glyph;
            if (glyphIndex == 1 && baseGlyphHeight != 700) currentGlyph = CreateVisibleGlyph(400, baseGlyphHeight);
            if (glyphHeights != null && glyphHeights.TryGetValue(glyphIndex, out int height))
                currentGlyph = CreateVisibleGlyph(glyphWidths != null && glyphWidths.TryGetValue(glyphIndex, out int glyphWidth) ? glyphWidth : 400, height,
                    glyphBottoms != null && glyphBottoms.TryGetValue(glyphIndex, out int bottom) ? bottom : 0,
                    glyphLefts != null && glyphLefts.TryGetValue(glyphIndex, out int left) ? left : 0);
            if (blankGlyphIds != null && blankGlyphIds.Contains(glyphIndex)) currentGlyph = new byte[glyph.Length];
            int byteOffset = (glyphIndex - (inkedNotdef ? 0 : 1)) * glyph.Length;
            Array.Copy(currentGlyph, 0, glyf, byteOffset, glyph.Length);
            WriteUInt16(loca, (glyphIndex + 1) * 2, checked((ushort)((byteOffset + glyph.Length) / 2)));
        }
        if (!includeTrailingMetric && glyphCount == 2) hmtx = new byte[] { 0x01, 0xF4, 0x00, 0x00 };
        var maxp = new byte[] { 0x00, 0x01, 0x00, 0x00, 0x00, 0x00 };
        WriteUInt16(maxp, 4, checked((ushort)glyphCount));
        // Independent oracles (MATH, HarfBuzz) read the complete TrueType 1.0 maxp record;
        // HarfBuzz also ignores an hhea without its 1.0 version, falling back to default advances.
        if (math != null || strictHeaders) {
            Array.Resize(ref maxp, 32);
            WriteUInt16(maxp, 6, 4); // maxPoints
            WriteUInt16(maxp, 8, 1); // maxContours
            WriteUInt16(maxp, 14, 1); // maxZones
        }
        byte[] hhea = CreateHheaTable(ascender, descender);
        if (strictHeaders) WriteUInt16(hhea, 0, 1);
        if (glyphAdvances != null) {
            hmtx = new byte[checked(glyphCount * 4)];
            for (int index = 0; index < glyphCount; index++) {
                WriteUInt16(hmtx, index * 4, glyphAdvances.TryGetValue(index, out ushort advance) ? advance : (ushort)500);
            }
            WriteUInt16(hhea, 34, checked((ushort)glyphCount));
        }
        var tables = new List<(string Tag, byte[] Data)> {
            ("cmap", cmap),
            ("glyf", glyf),
            ("head", CreateHeadTable()),
            ("hhea", hhea),
            ("hmtx", hmtx),
            ("loca", loca),
            ("maxp", maxp),
            ("name", new byte[6])
        };
        if (tracking != null) tables.Add(("trak", tracking));
        if (kern != null) tables.Add(("kern", kern));
        if (gsub != null) tables.Add(("GSUB", gsub));
        if (gpos != null) tables.Add(("GPOS", gpos));
        if (colr != null) tables.Add(("COLR", colr));
        if (cpal != null) tables.Add(("CPAL", cpal));
        if (math != null) tables.Add(("MATH", math));
        if (os2 != null) tables.Add(("OS/2", os2));
        if (vdmx != null) tables.Add(("VDMX", vdmx));
        if (additionalTables != null) tables.AddRange(additionalTables);

        int tableDirectoryLength = 12 + (tables.Count * 16);
        var offsets = new int[tables.Count];
        int offset = tableDirectoryLength;
        for (int index = 0; index < tables.Count; index++) {
            offsets[index] = offset;
            offset += Align4(tables[index].Data.Length);
        }

        var font = new byte[offset];
        WriteUInt32(font, 0, 0x00010000);
        WriteUInt16(font, 4, (ushort)tables.Count);
        for (int index = 0; index < tables.Count; index++) {
            int record = 12 + (index * 16);
            WriteTag(font, record, tables[index].Tag);
            WriteUInt32(font, record + 8, (uint)offsets[index]);
            WriteUInt32(font, record + 12, (uint)tables[index].Data.Length);
            Array.Copy(tables[index].Data, 0, font, offsets[index], tables[index].Data.Length);
        }

        return font;
    }

    private static byte[] CreateColrV0() {
        var table = new byte[28];
        WriteUInt16(table, 0, 0);
        WriteUInt16(table, 2, 1);
        WriteUInt32(table, 4, 14);
        WriteUInt32(table, 8, 20);
        WriteUInt16(table, 12, 2);
        WriteUInt16(table, 14, 1);
        WriteUInt16(table, 16, 0);
        WriteUInt16(table, 18, 2);
        WriteUInt16(table, 20, 2);
        WriteUInt16(table, 22, 0);
        WriteUInt16(table, 24, 3);
        WriteUInt16(table, 26, 1);
        return table;
    }

    private static byte[] CreatePairPositioningGpos() {
        var table = new byte[86];
        WriteUInt16(table, 0, 1);
        WriteUInt16(table, 2, 0);
        WriteUInt16(table, 4, 10);
        WriteUInt16(table, 6, 30);
        WriteUInt16(table, 8, 44);

        WriteUInt16(table, 10, 1);
        WriteTag(table, 12, "DFLT");
        WriteUInt16(table, 16, 8);
        WriteUInt16(table, 18, 4);
        WriteUInt16(table, 20, 0);
        WriteUInt16(table, 22, 0);
        WriteUInt16(table, 24, ushort.MaxValue);
        WriteUInt16(table, 26, 1);
        WriteUInt16(table, 28, 0);

        WriteUInt16(table, 30, 1);
        WriteTag(table, 32, "kern");
        WriteUInt16(table, 36, 8);
        WriteUInt16(table, 38, 0);
        WriteUInt16(table, 40, 1);
        WriteUInt16(table, 42, 0);

        WriteUInt16(table, 44, 1);
        WriteUInt16(table, 46, 4);
        WriteUInt16(table, 48, 2);
        WriteUInt16(table, 50, 0);
        WriteUInt16(table, 52, 1);
        WriteUInt16(table, 54, 8);

        WriteUInt16(table, 56, 1);
        WriteUInt16(table, 58, 12);
        WriteUInt16(table, 60, 5);
        WriteUInt16(table, 62, 5);
        WriteUInt16(table, 64, 1);
        WriteUInt16(table, 66, 18);
        WriteUInt16(table, 68, 1);
        WriteUInt16(table, 70, 1);
        WriteUInt16(table, 72, 1);
        WriteUInt16(table, 74, 1);
        WriteUInt16(table, 76, 2);
        WriteInt16(table, 78, -10);
        WriteInt16(table, 80, -20);
        WriteInt16(table, 82, -30);
        WriteInt16(table, 84, -40);
        return table;
    }

    private static byte[] CreateMultipleGsub(ushort firstReplacement = 3, ushort secondReplacement = 4, string? scriptTag = null, string featureTag = "ccmp") {
        var data = new byte[scriptTag == null ? 60 : 80];
        WriteUInt32(data, 0, 0x00010000);
        WriteUInt16(data, 4, 10);
        WriteUInt16(data, 6, 12);
        WriteUInt16(data, 8, 26);
        WriteUInt16(data, 10, 0);
        WriteUInt16(data, 12, 1);
        WriteTag(data, 14, featureTag);
        WriteUInt16(data, 18, 8);
        WriteUInt16(data, 20, 0);
        WriteUInt16(data, 22, 1);
        WriteUInt16(data, 24, 0);
        WriteUInt16(data, 26, 1);
        WriteUInt16(data, 28, 4);
        WriteUInt16(data, 30, 2);
        WriteUInt16(data, 32, 0);
        WriteUInt16(data, 34, 1);
        WriteUInt16(data, 36, 8);
        WriteUInt16(data, 38, 1);
        WriteUInt16(data, 40, 10);
        WriteUInt16(data, 42, 1);
        WriteUInt16(data, 44, 16);
        WriteUInt16(data, 48, 1);
        WriteUInt16(data, 50, 1);
        WriteUInt16(data, 52, 1);
        WriteUInt16(data, 54, 2);
        WriteUInt16(data, 56, firstReplacement);
        WriteUInt16(data, 58, secondReplacement);
        if (scriptTag != null) {
            WriteUInt16(data, 4, 60); WriteUInt16(data, 60, 1); WriteTag(data, 62, scriptTag);
            WriteUInt16(data, 66, 8); WriteUInt16(data, 68, 4); WriteUInt16(data, 70, 0);
            WriteUInt16(data, 72, 0); WriteUInt16(data, 74, 0xFFFF); WriteUInt16(data, 76, 1); WriteUInt16(data, 78, 0);
        }
        return data;
    }

    private static byte[] CreateContextualGsub(ushort nestedLookupFlags = 0, ushort nestedLookupType = 1) {
        var data = new byte[88];
        WriteUInt32(data, 0, 0x00010000);
        WriteUInt16(data, 4, 10);
        WriteUInt16(data, 6, 12);
        WriteUInt16(data, 8, 26);
        WriteUInt16(data, 10, 0);
        WriteUInt16(data, 12, 1);
        WriteTag(data, 14, "calt");
        WriteUInt16(data, 18, 8);
        WriteUInt16(data, 20, 0);
        WriteUInt16(data, 22, 1);
        WriteUInt16(data, 24, 0);
        WriteUInt16(data, 26, 2);
        WriteUInt16(data, 28, 6);
        WriteUInt16(data, 30, 40);
        WriteUInt16(data, 32, 5);
        WriteUInt16(data, 34, 0);
        WriteUInt16(data, 36, 1);
        WriteUInt16(data, 38, 8);
        WriteUInt16(data, 40, 3);
        WriteUInt16(data, 42, 2);
        WriteUInt16(data, 44, 1);
        WriteUInt16(data, 46, 14);
        WriteUInt16(data, 48, 20);
        WriteUInt16(data, 50, 1);
        WriteUInt16(data, 52, 1);
        WriteUInt16(data, 54, 1);
        WriteUInt16(data, 56, 1);
        WriteUInt16(data, 58, 1);
        WriteUInt16(data, 60, 1);
        WriteUInt16(data, 62, 1);
        WriteUInt16(data, 64, 2);
        WriteUInt16(data, 66, nestedLookupType);
        WriteUInt16(data, 68, nestedLookupFlags);
        WriteUInt16(data, 70, 1);
        WriteUInt16(data, 72, 8);
        WriteUInt16(data, 74, 2);
        WriteUInt16(data, 76, 8);
        WriteUInt16(data, 78, 1);
        WriteUInt16(data, 80, 3);
        WriteUInt16(data, 82, 1);
        WriteUInt16(data, 84, 1);
        WriteUInt16(data, 86, 2);
        return data;
    }

    private static byte[] CreateCpalV1() {
        var table = new byte[52];
        WriteUInt16(table, 0, 1);
        WriteUInt16(table, 2, 2);
        WriteUInt16(table, 4, 2);
        WriteUInt16(table, 6, 4);
        WriteUInt32(table, 8, 28);
        WriteUInt16(table, 12, 0);
        WriteUInt16(table, 14, 2);
        WriteUInt32(table, 16, 44);
        WriteUInt32(table, 20, 0);
        WriteUInt32(table, 24, 0);
        WriteBgra(table, 28, 255, 0, 0, 255);
        WriteBgra(table, 32, 0, 0, 255, 255);
        WriteBgra(table, 36, 255, 255, 0, 255);
        WriteBgra(table, 40, 0, 128, 0, 255);
        WriteUInt32(table, 44, 1);
        WriteUInt32(table, 48, 2);
        return table;
    }

    private static void WriteBgra(byte[] data, int offset, byte red, byte green, byte blue, byte alpha) {
        data[offset] = blue;
        data[offset + 1] = green;
        data[offset + 2] = red;
        data[offset + 3] = alpha;
    }

    private static void WriteInt16(byte[] data, int offset, short value) =>
        WriteUInt16(data, offset, unchecked((ushort)value));

    internal static byte[] CreateFontCollection(params int[] scalars) {
        byte[] first = CreateFont('A');
        byte[] second = CreateFont(scalars);
        const int headerLength = 20;
        int firstOffset = headerLength;
        int secondOffset = Align4(firstOffset + first.Length);
        var collection = new byte[secondOffset + second.Length];
        WriteTag(collection, 0, "ttcf");
        WriteUInt32(collection, 4, 0x00010000);
        WriteUInt32(collection, 8, 2);
        WriteUInt32(collection, 12, (uint)firstOffset);
        WriteUInt32(collection, 16, (uint)secondOffset);
        CopyCollectionFace(first, collection, firstOffset);
        CopyCollectionFace(second, collection, secondOffset);
        return collection;
    }

    internal static byte[] CreateWoff(byte[] openTypeData, bool compressTables = true) {
        if (openTypeData == null || openTypeData.Length < 12) throw new ArgumentException("OpenType data is required.", nameof(openTypeData));
        int tableCount = ReadUInt16(openTypeData, 4);
        int woffDirectoryLength = 44 + tableCount * 20;
        var records = new List<(uint Tag, byte[] Data, byte[] Encoded, uint Checksum, int Offset)>(tableCount);
        int offset = woffDirectoryLength;
        for (int index = 0; index < tableCount; index++) {
            int sfntRecord = 12 + index * 16;
            uint tag = ReadUInt32(openTypeData, sfntRecord);
            int tableOffset = checked((int)ReadUInt32(openTypeData, sfntRecord + 8));
            int tableLength = checked((int)ReadUInt32(openTypeData, sfntRecord + 12));
            var table = new byte[tableLength];
            Array.Copy(openTypeData, tableOffset, table, 0, tableLength);
            byte[] compressed = compressTables ? CompressZlib(table) : table;
            byte[] encoded = compressed.Length < table.Length ? compressed : table;
            records.Add((tag, table, encoded, CalculateTableChecksum(tag, table), offset));
            offset += Align4(encoded.Length);
        }

        var woff = new byte[offset];
        WriteUInt32(woff, 0, 0x774F4646);
        WriteUInt32(woff, 4, ReadUInt32(openTypeData, 0));
        WriteUInt32(woff, 8, (uint)woff.Length);
        WriteUInt16(woff, 12, (ushort)tableCount);
        WriteUInt32(woff, 16, (uint)openTypeData.Length);
        for (int index = 0; index < records.Count; index++) {
            var record = records[index];
            int directoryRecord = 44 + index * 20;
            WriteUInt32(woff, directoryRecord, record.Tag);
            WriteUInt32(woff, directoryRecord + 4, (uint)record.Offset);
            WriteUInt32(woff, directoryRecord + 8, (uint)record.Encoded.Length);
            WriteUInt32(woff, directoryRecord + 12, (uint)record.Data.Length);
            WriteUInt32(woff, directoryRecord + 16, record.Checksum);
            Array.Copy(record.Encoded, 0, woff, record.Offset, record.Encoded.Length);
        }
        return woff;
    }

    private static byte[] CompressZlib(byte[] data) {
        using var output = new MemoryStream();
        output.WriteByte(0x78);
        output.WriteByte(0x9C);
        using (var deflate = new DeflateStream(output, CompressionLevel.Optimal, leaveOpen: true)) {
            deflate.Write(data, 0, data.Length);
        }
        uint checksum = Adler32(data);
        output.WriteByte((byte)(checksum >> 24));
        output.WriteByte((byte)(checksum >> 16));
        output.WriteByte((byte)(checksum >> 8));
        output.WriteByte((byte)checksum);
        return output.ToArray();
    }

    private static uint Adler32(byte[] data) {
        const uint modulus = 65521;
        uint a = 1;
        uint b = 0;
        foreach (byte value in data) {
            a = (a + value) % modulus;
            b = (b + a) % modulus;
        }
        return (b << 16) | a;
    }

    private static uint CalculateChecksum(byte[] data) {
        uint checksum = 0;
        for (int offset = 0; offset < data.Length; offset += 4) {
            uint value = (uint)data[offset] << 24;
            if (offset + 1 < data.Length) value |= (uint)data[offset + 1] << 16;
            if (offset + 2 < data.Length) value |= (uint)data[offset + 2] << 8;
            if (offset + 3 < data.Length) value |= data[offset + 3];
            checksum = unchecked(checksum + value);
        }
        return checksum;
    }

    private static uint CalculateTableChecksum(uint tag, byte[] data) {
        if (tag != 0x68656164 || data.Length < 12) return CalculateChecksum(data);
        var normalized = (byte[])data.Clone();
        WriteUInt32(normalized, 8, 0);
        return CalculateChecksum(normalized);
    }

    internal sealed class RecordingProvider : IOfficeTextShapingProvider {
        private readonly object _gate = new();
        private readonly List<OfficeTextShapingRequest> _requests = new();

        internal IReadOnlyList<OfficeTextShapingRequest> Requests {
            get {
                lock (_gate) return _requests.ToArray();
            }
        }

        public OfficeTextShapingResult? ShapeText(OfficeTextShapingRequest request) {
            lock (_gate) _requests.Add(request);
            var glyphs = new List<OfficeShapedGlyph>();
            int textIndex = 0;
            foreach (string element in OfficeTextElements.Enumerate(request.Text)) {
                glyphs.Add(new OfficeShapedGlyph(1, element, textIndex, advanceWidth: 500));
                textIndex += element.Length;
            }
            return new OfficeTextShapingResult(glyphs);
        }
    }

    private static byte[] CreateFormat12Cmap(int[] scalars) {
        var ordered = new SortedSet<int>(scalars);
        var data = new byte[28 + (ordered.Count * 12)];
        WriteUInt16(data, 2, 1);
        WriteUInt16(data, 4, 3);
        WriteUInt16(data, 6, 10);
        WriteUInt32(data, 8, 12);
        WriteUInt16(data, 12, 12);
        WriteUInt32(data, 16, (uint)(16 + (ordered.Count * 12)));
        WriteUInt32(data, 24, (uint)ordered.Count);
        int offset = 28;
        foreach (int scalar in ordered) {
            WriteUInt32(data, offset, (uint)scalar);
            WriteUInt32(data, offset + 4, (uint)scalar);
            WriteUInt32(data, offset + 8, 1);
            offset += 12;
        }
        return data;
    }

    private static byte[] CreateDistinctFormat12Cmap(int[] orderedScalars) {
        var data = new byte[28 + (orderedScalars.Length * 12)];
        WriteUInt16(data, 2, 1);
        WriteUInt16(data, 4, 3);
        WriteUInt16(data, 6, 10);
        WriteUInt32(data, 8, 12);
        WriteUInt16(data, 12, 12);
        WriteUInt32(data, 16, (uint)(16 + (orderedScalars.Length * 12)));
        WriteUInt32(data, 24, (uint)orderedScalars.Length);
        for (int index = 0; index < orderedScalars.Length; index++) {
            int offset = 28 + (index * 12);
            WriteUInt32(data, offset, checked((uint)orderedScalars[index]));
            WriteUInt32(data, offset + 4, checked((uint)orderedScalars[index]));
            WriteUInt32(data, offset + 8, checked((uint)(index + 1)));
        }
        return data;
    }

    private static byte[] CreateUnicodeCmapWithVariationSequence(
        int scalar,
        int variationSelector,
        int? nonDefaultGlyph,
        int variationPlatform,
        int variationEncoding,
        int nonDefaultMappingCount = 1,
        int? spaceGlyph = null) {
        const int cmapHeaderLength = 20;
        int format12Length = spaceGlyph.HasValue ? 40 : 28;
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(nonDefaultMappingCount);
        int format14Length = nonDefaultGlyph.HasValue ? checked(25 + nonDefaultMappingCount * 5) : 29;
        int format12 = cmapHeaderLength;
        int format14 = format12 + format12Length;
        var data = new byte[cmapHeaderLength + format12Length + format14Length];
        WriteUInt16(data, 2, 2);

        WriteUInt16(data, 4, 3);
        WriteUInt16(data, 6, 10);
        WriteUInt32(data, 8, (uint)format12);
        WriteUInt16(data, 12, checked((ushort)variationPlatform));
        WriteUInt16(data, 14, checked((ushort)variationEncoding));
        WriteUInt32(data, 16, (uint)format14);

        WriteUInt16(data, format12, 12);
        WriteUInt32(data, format12 + 4, checked((uint)format12Length));
        WriteUInt32(data, format12 + 12, spaceGlyph.HasValue ? 2U : 1U);
        int group = format12 + 16;
        if (spaceGlyph.HasValue) {
            WriteUInt32(data, group, 0x20);
            WriteUInt32(data, group + 4, 0x20);
            WriteUInt32(data, group + 8, checked((uint)spaceGlyph.Value));
            group += 12;
        }
        WriteUInt32(data, group, checked((uint)scalar));
        WriteUInt32(data, group + 4, checked((uint)scalar));
        WriteUInt32(data, group + 8, 1);

        WriteUInt16(data, format14, 14);
        WriteUInt32(data, format14 + 2, (uint)format14Length);
        WriteUInt32(data, format14 + 6, 1);
        WriteUInt24(data, format14 + 10, variationSelector);
        WriteUInt32(data, format14 + 13, nonDefaultGlyph.HasValue ? 0U : 21U);
        WriteUInt32(data, format14 + 17, nonDefaultGlyph.HasValue ? 21U : 0U);
        WriteUInt32(data, format14 + 21, nonDefaultGlyph.HasValue ? checked((uint)nonDefaultMappingCount) : 1U);
        if (nonDefaultGlyph.HasValue) {
            int firstScalar = checked(scalar - nonDefaultMappingCount + 1);
            for (int index = 0; index < nonDefaultMappingCount; index++) {
                int mapping = format14 + 25 + index * 5;
                WriteUInt24(data, mapping, firstScalar + index);
                WriteUInt16(data, mapping + 3, checked((ushort)nonDefaultGlyph.Value));
            }
        } else {
            WriteUInt24(data, format14 + 25, scalar);
            data[format14 + 28] = 0;
        }
        return data;
    }

    private static byte[] CreateFormat12Cmap(
        int firstScalar,
        int firstGlyph,
        int secondScalar,
        int secondGlyph, int? thirdScalar = null, int thirdGlyph = 0) {
        var mappings = thirdScalar.HasValue ? new[] {
            (Scalar: firstScalar, Glyph: firstGlyph),
            (Scalar: secondScalar, Glyph: secondGlyph),
            (Scalar: thirdScalar.Value, Glyph: thirdGlyph)
        } : new[] {
            (Scalar: firstScalar, Glyph: firstGlyph),
            (Scalar: secondScalar, Glyph: secondGlyph)
        };
        Array.Sort(mappings, static (left, right) => left.Scalar.CompareTo(right.Scalar));
        var data = new byte[28 + mappings.Length * 12];
        WriteUInt16(data, 2, 1);
        WriteUInt16(data, 4, 3);
        WriteUInt16(data, 6, 10);
        WriteUInt32(data, 8, 12);
        WriteUInt16(data, 12, 12);
        WriteUInt32(data, 16, (uint)(16 + mappings.Length * 12));
        WriteUInt32(data, 24, (uint)mappings.Length);
        for (int index = 0; index < mappings.Length; index++) {
            int offset = 28 + (index * 12);
            WriteUInt32(data, offset, checked((uint)mappings[index].Scalar));
            WriteUInt32(data, offset + 4, checked((uint)mappings[index].Scalar));
            WriteUInt32(data, offset + 8, checked((uint)mappings[index].Glyph));
        }
        return data;
    }

    private static byte[] CreateKernTable(ushort leftGlyph, ushort rightGlyph, short adjustment, bool reciprocal = false) {
        var data = new byte[reciprocal ? 30 : 24];
        WriteUInt16(data, 2, 1);
        WriteUInt16(data, 6, (ushort)(data.Length - 4));
        WriteUInt16(data, 8, 1);
        WriteUInt16(data, 10, reciprocal ? (ushort)2 : (ushort)1);
        WriteUInt16(data, 12, reciprocal ? (ushort)12 : (ushort)6);
        WriteUInt16(data, 14, reciprocal ? (ushort)1 : (ushort)0);
        WriteUInt16(data, 18, leftGlyph);
        WriteUInt16(data, 20, rightGlyph);
        WriteUInt16(data, 22, unchecked((ushort)adjustment));
        if (reciprocal) {
            WriteUInt16(data, 24, rightGlyph);
            WriteUInt16(data, 26, leftGlyph);
            WriteUInt16(data, 28, unchecked((ushort)adjustment));
        }
        return data;
    }

    private static byte[] CreateLigatureGsub(string featureTag, ushort firstGlyph, ushort secondGlyph, ushort ligatureGlyph, string? scriptTag = null, ushort lookupFlags = 0, ushort subtableFormat = 1) {
        if (featureTag == null || featureTag.Length != 4) throw new ArgumentException("Feature tags must contain four characters.", nameof(featureTag));
        var data = new byte[scriptTag == null ? 62 : 82];
        WriteUInt32(data, 0, 0x00010000);
        WriteUInt16(data, 4, 10);
        WriteUInt16(data, 6, 12);
        WriteUInt16(data, 8, 26);
        WriteUInt16(data, 10, 0);
        WriteUInt16(data, 12, 1);
        WriteTag(data, 14, featureTag);
        WriteUInt16(data, 18, 8);
        WriteUInt16(data, 20, 0);
        WriteUInt16(data, 22, 1);
        WriteUInt16(data, 24, 0);
        WriteUInt16(data, 26, 1);
        WriteUInt16(data, 28, 4);
        WriteUInt16(data, 30, 4);
        WriteUInt16(data, 32, lookupFlags);
        WriteUInt16(data, 34, 1);
        WriteUInt16(data, 36, 8);
        // Ligature subtables have only format 1, so another number stands for a lookup that shaping declines.
        WriteUInt16(data, 38, subtableFormat);
        WriteUInt16(data, 40, 18);
        WriteUInt16(data, 42, 1);
        WriteUInt16(data, 44, 8);
        WriteUInt16(data, 46, 1);
        WriteUInt16(data, 48, 4);
        WriteUInt16(data, 50, ligatureGlyph);
        WriteUInt16(data, 52, 2);
        WriteUInt16(data, 54, secondGlyph);
        WriteUInt16(data, 56, 1);
        WriteUInt16(data, 58, 1);
        WriteUInt16(data, 60, firstGlyph);
        if (scriptTag != null) {
            WriteUInt16(data, 4, 62);
            WriteUInt16(data, 62, 1);
            WriteTag(data, 64, scriptTag);
            WriteUInt16(data, 68, 8);
            WriteUInt16(data, 70, 4);
            WriteUInt16(data, 72, 0);
            WriteUInt16(data, 74, 0);
            WriteUInt16(data, 76, 0xFFFF);
            WriteUInt16(data, 78, 1);
            WriteUInt16(data, 80, 0);
        }
        return data;
    }

    private static byte[] CreateUnicodeCmapWithFallback(int bmpScalar, int supplementalScalar) {
        byte[] format12 = CreateFormat12Cmap(new[] { supplementalScalar });
        const int cmapHeaderLength = 20;
        const int format4Length = 32;
        var data = new byte[cmapHeaderLength + (format12.Length - 12) + format4Length];
        WriteUInt16(data, 2, 2);
        WriteUInt16(data, 4, 3);
        WriteUInt16(data, 6, 10);
        WriteUInt32(data, 8, cmapHeaderLength);
        WriteUInt16(data, 12, 3);
        WriteUInt16(data, 14, 1);
        int format4Offset = cmapHeaderLength + format12.Length - 12;
        WriteUInt32(data, 16, (uint)format4Offset);
        Array.Copy(format12, 12, data, cmapHeaderLength, format12.Length - 12);

        WriteUInt16(data, format4Offset, 4);
        WriteUInt16(data, format4Offset + 2, format4Length);
        WriteUInt16(data, format4Offset + 6, 4);
        WriteUInt16(data, format4Offset + 8, 4);
        WriteUInt16(data, format4Offset + 10, 1);
        WriteUInt16(data, format4Offset + 14, (ushort)bmpScalar);
        WriteUInt16(data, format4Offset + 16, 0xFFFF);
        WriteUInt16(data, format4Offset + 20, (ushort)bmpScalar);
        WriteUInt16(data, format4Offset + 22, 0xFFFF);
        WriteUInt16(data, format4Offset + 24, unchecked((ushort)(1 - bmpScalar)));
        WriteUInt16(data, format4Offset + 26, 1);
        return data;
    }

    private static byte[] CreateConflictingUnicodeCmapFallback(int bmpScalar, int supplementalScalar) {
        const int recordCount = 3;
        const int headerLength = 4 + recordCount * 8;
        const int format12Length = 28;
        const int format4Length = 32;
        int selectedFormat12 = headerLength;
        int format4 = selectedFormat12 + format12Length;
        int unicodeFormat12 = format4 + format4Length;
        var data = new byte[unicodeFormat12 + format12Length];
        WriteUInt16(data, 2, recordCount);

        WriteUInt16(data, 4, 3);
        WriteUInt16(data, 6, 10);
        WriteUInt32(data, 8, (uint)selectedFormat12);
        WriteUInt16(data, 12, 3);
        WriteUInt16(data, 14, 1);
        WriteUInt32(data, 16, (uint)format4);
        WriteUInt16(data, 20, 0);
        WriteUInt16(data, 22, 4);
        WriteUInt32(data, 24, (uint)unicodeFormat12);

        WriteFormat12Subtable(data, selectedFormat12, supplementalScalar, 1);
        WriteFormat4Subtable(data, format4, bmpScalar, 1);
        WriteFormat12Subtable(data, unicodeFormat12, bmpScalar, 2);
        return data;
    }

    private static void WriteFormat12Subtable(byte[] data, int offset, int scalar, int glyph) {
        WriteUInt16(data, offset, 12);
        WriteUInt32(data, offset + 4, 28);
        WriteUInt32(data, offset + 12, 1);
        WriteUInt32(data, offset + 16, (uint)scalar);
        WriteUInt32(data, offset + 20, (uint)scalar);
        WriteUInt32(data, offset + 24, (uint)glyph);
    }

    private static void WriteFormat4Subtable(byte[] data, int offset, int scalar, int glyph) {
        WriteUInt16(data, offset, 4);
        WriteUInt16(data, offset + 2, 32);
        WriteUInt16(data, offset + 6, 4);
        WriteUInt16(data, offset + 8, 4);
        WriteUInt16(data, offset + 10, 1);
        WriteUInt16(data, offset + 14, (ushort)scalar);
        WriteUInt16(data, offset + 16, 0xFFFF);
        WriteUInt16(data, offset + 20, (ushort)scalar);
        WriteUInt16(data, offset + 22, 0xFFFF);
        WriteUInt16(data, offset + 24, unchecked((ushort)(glyph - scalar)));
        WriteUInt16(data, offset + 26, 1);
    }

    private static byte[] CreateVisibleGlyph(int width, int height = 700, int bottom = 0, int left = 0) {
        var glyph = new byte[34];
        WriteUInt16(glyph, 0, 1);
        WriteUInt16(glyph, 2, unchecked((ushort)left));
        WriteUInt16(glyph, 6, checked((ushort)(width + left)));
        WriteUInt16(glyph, 4, checked((ushort)bottom));
        WriteUInt16(glyph, 8, checked((ushort)(height + bottom)));
        WriteUInt16(glyph, 10, 3);
        glyph[14] = 0x01;
        glyph[15] = 0x01;
        glyph[16] = 0x01;
        glyph[17] = 0x01;
        WriteUInt16(glyph, 20, checked((ushort)width));
        WriteUInt16(glyph, 18, unchecked((ushort)left));
        WriteUInt16(glyph, 24, unchecked((ushort)-width));
        WriteUInt16(glyph, 30, checked((ushort)height));
        WriteUInt16(glyph, 26, checked((ushort)bottom));
        return glyph;
    }

    private static byte[] CreateHeadTable() {
        var table = new byte[54];
        WriteUInt16(table, 18, 1000);
        return table;
    }

    private static byte[] CreateHheaTable(int ascender = 800, int descender = -200) {
        var table = new byte[36];
        WriteUInt16(table, 4, checked((ushort)ascender));
        WriteUInt16(table, 6, unchecked((ushort)descender));
        WriteUInt16(table, 34, 1);
        return table;
    }

    private static void CopyCollectionFace(byte[] source, byte[] destination, int destinationOffset) {
        Array.Copy(source, 0, destination, destinationOffset, source.Length);
        int tableCount = ReadUInt16(source, 4);
        for (int index = 0; index < tableCount; index++) {
            int sourceRecord = 12 + (index * 16);
            int destinationRecord = destinationOffset + sourceRecord;
            uint tableOffset = ReadUInt32(source, sourceRecord + 8);
            WriteUInt32(destination, destinationRecord + 8, checked((uint)destinationOffset + tableOffset));
        }
    }

    private static int Align4(int value) => (value + 3) & ~3;

    private static void WriteTag(byte[] data, int offset, string tag) {
        for (int index = 0; index < 4; index++) data[offset + index] = (byte)tag[index];
    }

    private static void WriteUInt16(byte[] data, int offset, ushort value) {
        data[offset] = (byte)(value >> 8);
        data[offset + 1] = (byte)value;
    }

    private static void WriteUInt24(byte[] data, int offset, int value) {
        data[offset] = (byte)(value >> 16);
        data[offset + 1] = (byte)(value >> 8);
        data[offset + 2] = (byte)value;
    }

    private static void WriteUInt32(byte[] data, int offset, uint value) {
        data[offset] = (byte)(value >> 24);
        data[offset + 1] = (byte)(value >> 16);
        data[offset + 2] = (byte)(value >> 8);
        data[offset + 3] = (byte)value;
    }

    private static ushort ReadUInt16(byte[] data, int offset) =>
        (ushort)((data[offset] << 8) | data[offset + 1]);

    private static uint ReadUInt32(byte[] data, int offset) =>
        ((uint)data[offset] << 24) |
        ((uint)data[offset + 1] << 16) |
        ((uint)data[offset + 2] << 8) |
        data[offset + 3];
}
