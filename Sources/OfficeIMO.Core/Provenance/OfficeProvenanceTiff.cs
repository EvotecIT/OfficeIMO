using OfficeIMO.Drawing;

namespace OfficeIMO.Provenance;

internal static partial class OfficeProvenanceTiff {
    internal const ushort C2paTag = 0xCD41;
    private const ushort XmpTag = 700;
    private const ushort ByteType = 1;
    private const ushort ShortType = 3;
    private const ushort LongType = 4;
    private const ushort UndefinedType = 7;
    private const ushort IfdType = 13;
    private const ushort Long8Type = 16;
    private const ushort Ifd8Type = 18;
    private const ushort StripOffsetsTag = 273;
    private const ushort StripByteCountsTag = 279;
    private const ushort ImageWidthTag = 256;
    private const ushort ImageLengthTag = 257;
    private const ushort BitsPerSampleTag = 258;
    private const ushort CompressionTag = 259;
    private const ushort PhotometricInterpretationTag = 262;
    private const ushort SamplesPerPixelTag = 277;
    private const ushort RowsPerStripTag = 278;
    private const ushort TileOffsetsTag = 324;
    private const ushort TileByteCountsTag = 325;
    private const ushort JpegInterchangeFormatTag = 513;
    private const ushort JpegInterchangeFormatLengthTag = 514;
    private const ushort SubIfdsTag = 330;

    internal static void Inspect(byte[] data, OfficeProvenanceOptions options, OfficeProvenanceContext context) {
        List<TiffIfd> ifds = ReadIfds(data, options);
        int reachableC2paCount = ifds.Sum(static ifd => ifd.Entries.Count(static entry => entry.Tag == C2paTag));
        bool allEntriesHaveValidStorage = HasValidEntryStorage(data, ifds);
        var processedXmpRanges = new HashSet<long>();
        long processedXmpBytes = 0;
        for (int ifdIndex = 0; ifdIndex < ifds.Count; ifdIndex++) {
            TiffIfd ifd = ifds[ifdIndex];
            int xmpTagCount = ifd.Entries.Count(static entry => entry.Tag == XmpTag);
            foreach (TiffEntry entry in ifd.Entries) {
                if (entry.Tag == XmpTag && (entry.Type == ByteType || entry.Type == UndefinedType) &&
                    TryGetPayload(data, entry, options.MaxAssetBytes, out int xmpOffset, out int xmpLength)) {
                    if (!ReserveXmpPayloadRange(processedXmpRanges, ref processedXmpBytes, xmpOffset, xmpLength,
                        options.MaxExpandedContainerBytes)) continue;
                    byte[] packet = new byte[xmpLength];
                    Buffer.BlockCopy(data, xmpOffset, packet, 0, xmpLength);
                    OfficeProvenanceXmp.Inspect(
                        packet,
                        options,
                        context,
                        $"TIFF/IFD[{ifdIndex}]/XMP@{entry.Offset}",
                        carrierIsStructurallyValid: allEntriesHaveValidStorage && xmpTagCount == 1 && ifd.TagsAreSorted && entry.Type == ByteType);
                    continue;
                }
                if (entry.Tag != C2paTag) continue;
                int payloadOffset = 0, payloadLength = 0;
                bool valid = allEntriesHaveValidStorage && ifd.TagsAreSorted && reachableC2paCount == 1 && IsCredentialDirectory(data, ifds, ifd) &&
                    HasCompletePrimaryImage(data, ifds[0], options) &&
                    entry.Type == UndefinedType && TryGetPayload(data, entry, options.MaxManifestBytes, out payloadOffset, out payloadLength) &&
                    OfficeC2paManifestStore.IsValid(
                        data, payloadOffset, payloadLength, options.MaxManifestBytes, options.MaxContainerEntries, out _);
                string location = $"TIFF/IFD[{ifdIndex}]/0xCD41@{entry.Offset}";
                context.Add(new OfficeProvenanceEvidence(OfficeProvenanceCarrierKind.C2paManifest, location, valid, entry.Count > long.MaxValue ? long.MaxValue : (long)entry.Count)
                    .WithManifest(valid ? OfficeC2paManifestStore.TryDescribe(data, payloadOffset, payloadLength) : null)
                    .WithStore(options.CaptureC2paStores && reachableC2paCount == 1 && entry.Type == UndefinedType &&
                        TryGetPayload(data, entry, options.MaxManifestBytes, out int storeOffset, out int storeLength)
                        ? OfficeC2paStoreLocation.Create(options, data, storeOffset, storeLength, storeOffset, storeLength) : null));
                if (!IsCredentialDirectory(data, ifds, ifd)) {
                    context.Diagnostics.Add($"The C2PA TIFF tag at IFD {ifdIndex} is neither in the first IFD nor alone in the last one.");
                }
                if (!ifd.TagsAreSorted) context.Diagnostics.Add($"The TIFF tags at IFD {ifdIndex} are not sorted in ascending order.");
            }
        }
        InspectGeneratorFields(data, options, context, "TIFF", containerIsStructurallyValid: true);
    }

    internal static byte[] Remove(byte[] data, OfficeProvenanceRemovalOptions options, List<OfficeProvenanceChange> changes, out bool reserialized) {
        reserialized = false;
        if (!options.RemoveC2paManifests && !options.RemoveAiSourceMetadata) {
            return OfficeProvenanceBinary.CloneForOutput(data, options.EffectiveMaxOutputBytes);
        }
        List<TiffIfd> ifds = ReadIfds(data, options.Limits);
        int reachableC2paCount = ifds.Sum(static ifd => ifd.Entries.Count(static entry => entry.Tag == C2paTag));
        bool allEntriesHaveValidStorage = HasValidEntryStorage(data, ifds);
        byte[] output = OfficeProvenanceBinary.CloneForOutput(data, options.EffectiveMaxOutputBytes);
        var processedXmpRanges = new HashSet<long>();
        long processedXmpBytes = 0;
        for (int ifdIndex = 0; ifdIndex < ifds.Count; ifdIndex++) {
            TiffIfd ifd = ifds[ifdIndex];
            int xmpTagCount = ifd.Entries.Count(static entry => entry.Tag == XmpTag);
            var retained = new List<TiffEntry>(ifd.Entries.Count);
            foreach (TiffEntry entry in ifd.Entries) {
                if (entry.Tag == XmpTag && (entry.Type == ByteType || entry.Type == UndefinedType) &&
                    TryGetPayload(data, entry, options.Limits.MaxAssetBytes, out int xmpOffset, out int xmpLength)) {
                    if (!ReserveXmpPayloadRange(processedXmpRanges, ref processedXmpBytes, xmpOffset, xmpLength,
                        options.Limits.MaxExpandedContainerBytes)) {
                        retained.Add(entry);
                        continue;
                    }
                    byte[] packet = new byte[xmpLength];
                    Buffer.BlockCopy(data, xmpOffset, packet, 0, xmpLength);
                    var pendingChanges = new List<OfficeProvenanceChange>();
                    bool xmpCarrierIsStructurallyValid = allEntriesHaveValidStorage && xmpTagCount == 1 && ifd.TagsAreSorted && entry.Type == ByteType;
                    if ((xmpCarrierIsStructurallyValid || !options.RequireStructurallyValidCarrier) &&
                        OfficeProvenanceXmp.TryRemoveAiDeclarations(
                        packet,
                        options,
                        $"TIFF/IFD[{ifdIndex}]/XMP@{entry.Offset}",
                        pendingChanges,
                        out byte[] cleaned)) {
                        if (HasOverlappingValueStorage(
                            data,
                            ifds,
                            entry,
                            xmpOffset,
                            xmpLength,
                            options.Limits.MaxContainerEntries)) {
                            retained.Add(entry);
                            continue;
                        }
                        if (cleaned.Length > xmpLength) {
                            // The rewritten packet no longer fits its fixed allocation, so the carrier is kept as it is.
                            retained.Add(entry);
                            continue;
                        }
                        Buffer.BlockCopy(cleaned, 0, output, xmpOffset, cleaned.Length);
                        Array.Clear(output, xmpOffset + cleaned.Length, xmpLength - cleaned.Length);
                        foreach (TiffIfd candidateIfd in ifds) {
                            foreach (TiffEntry candidateEntry in candidateIfd.Entries) {
                                if (candidateEntry.Tag == XmpTag &&
                                    (candidateEntry.Type == ByteType || candidateEntry.Type == UndefinedType) &&
                                    TryGetPayload(data, candidateEntry, options.Limits.MaxAssetBytes, out int candidateOffset, out int candidateLength) &&
                                    candidateOffset == xmpOffset && candidateLength == xmpLength) {
                                    WriteEntryCount(output, candidateEntry, (ulong)cleaned.Length);
                                }
                            }
                        }
                        changes.AddRange(pendingChanges);
                        reserialized = true;
                    }
                    retained.Add(entry);
                    continue;
                }
                if (entry.Tag != C2paTag) { retained.Add(entry); continue; }
                bool valid = allEntriesHaveValidStorage && ifd.TagsAreSorted && reachableC2paCount == 1 && IsCredentialDirectory(data, ifds, ifd) &&
                    HasCompletePrimaryImage(data, ifds[0], options.Limits) &&
                    entry.Type == UndefinedType && TryGetPayload(data, entry, options.Limits.MaxManifestBytes, out int payloadOffset, out int payloadLength) &&
                    OfficeC2paManifestStore.IsValid(
                        data, payloadOffset, payloadLength, options.Limits.MaxManifestBytes, options.Limits.MaxContainerEntries, out _);
                if (options.RemoveC2paManifests && (valid || !options.RequireStructurallyValidCarrier)) {
                    changes.Add(new OfficeProvenanceChange(
                        OfficeProvenanceCarrierKind.C2paManifest,
                        $"TIFF/IFD[{ifdIndex}]/0xCD41@{entry.Offset}",
                        removedBytes: 0));
                } else {
                    retained.Add(entry);
                }
            }
            if (retained.Count == ifd.Entries.Count) continue;
            // A directory without entries is not allowed, so one that held only the credential leaves the chain.
            if (retained.Count == 0 && ifdIndex != 0 && TryUnlinkDirectory(data, output, ifds, ifd, options.Limits.MaxContainerEntries)) {
                reserialized = true;
                continue;
            }
            if (HasOverlappingIfdRewriteStorage(
                data,
                ifds,
                ifd,
                options.Limits.MaxContainerEntries)) {
                throw new InvalidDataException("TIFF IFD rewrite overlaps retained value or image data.");
            }
            RewriteIfd(output, ifd, retained);
            reserialized = true;
        }
        if (TryRemoveGeneratorFields(output, options, "TIFF", changes, containerIsStructurallyValid: true, out byte[] withoutGenerators)) {
            output = withoutGenerators;
            reserialized = true;
        }
        return output;
    }

    private static bool ReserveXmpPayloadRange(
        HashSet<long> processedRanges,
        ref long processedBytes,
        int offset,
        int length,
        long maximumBytes) {
        long key = ((long)offset << 32) | (uint)length;
        if (!processedRanges.Add(key)) return false;
        if (length < 0 || processedBytes > maximumBytes - length) {
            throw OfficeProvenanceLimitException.Create("MaxExpandedContainerBytes", null, "TIFF XMP payload processing exceeds the configured expanded-container limit.");
        }
        processedBytes += length;
        return true;
    }

    private static bool HasOverlappingValueStorage(
        byte[] data,
        List<TiffIfd> ifds,
        TiffEntry sourceEntry,
        int xmpOffset,
        int xmpLength,
        int maximumContainerEntries) {
        long xmpEnd = (long)xmpOffset + xmpLength;
        foreach (TiffIfd ifd in ifds) {
            long ifdEnd = (long)ifd.NextFieldOffset + ifd.NextFieldSize;
            if (ifd.Offset < xmpEnd && xmpOffset < ifdEnd) return true;
            foreach (TiffEntry entry in ifd.Entries) {
                if (!TryGetValueStorageRange(data, entry, out int offset, out int length)) continue;
                if (ReferenceEquals(entry, sourceEntry)) continue;
                long end = (long)offset + length;
                if (offset < xmpEnd && xmpOffset < end) return true;
            }
            if (HasOverlappingReferencedData(
                data,
                ifd,
                StripOffsetsTag,
                StripByteCountsTag,
                xmpOffset,
                xmpEnd,
                maximumContainerEntries) ||
                HasOverlappingReferencedData(
                    data,
                    ifd,
                    TileOffsetsTag,
                    TileByteCountsTag,
                    xmpOffset,
                    xmpEnd,
                    maximumContainerEntries) ||
                HasOverlappingReferencedData(
                    data,
                    ifd,
                    JpegInterchangeFormatTag,
                    JpegInterchangeFormatLengthTag,
                    xmpOffset,
                    xmpEnd,
                    maximumContainerEntries)) return true;
        }
        return false;
    }

    private static bool HasOverlappingIfdRewriteStorage(
        byte[] data,
        List<TiffIfd> ifds,
        TiffIfd rewrittenIfd,
        int maximumContainerEntries) {
        int rewriteOffset = rewrittenIfd.Offset;
        long rewriteEnd = (long)rewrittenIfd.NextFieldOffset + rewrittenIfd.NextFieldSize;
        foreach (TiffIfd ifd in ifds) {
            long ifdEnd = (long)ifd.NextFieldOffset + ifd.NextFieldSize;
            if (!ReferenceEquals(ifd, rewrittenIfd) && ifd.Offset < rewriteEnd && rewriteOffset < ifdEnd) return true;
            foreach (TiffEntry entry in ifd.Entries) {
                if (!TryGetValueStorageRange(data, entry, out int offset, out int length)) continue;
                if (ReferenceEquals(ifd, rewrittenIfd) && length <= entry.InlineSize) continue;
                long end = (long)offset + length;
                if (offset < rewriteEnd && rewriteOffset < end) return true;
            }
            if (HasOverlappingReferencedData(
                data,
                ifd,
                StripOffsetsTag,
                StripByteCountsTag,
                rewriteOffset,
                rewriteEnd,
                maximumContainerEntries) ||
                HasOverlappingReferencedData(
                    data,
                    ifd,
                    TileOffsetsTag,
                    TileByteCountsTag,
                    rewriteOffset,
                    rewriteEnd,
                    maximumContainerEntries) ||
                HasOverlappingReferencedData(
                    data,
                    ifd,
                    JpegInterchangeFormatTag,
                    JpegInterchangeFormatLengthTag,
                    rewriteOffset,
                    rewriteEnd,
                    maximumContainerEntries)) return true;
        }
        return false;
    }

    private static bool HasOverlappingReferencedData(
        byte[] data,
        TiffIfd ifd,
        ushort offsetsTag,
        ushort byteCountsTag,
        int xmpOffset,
        long xmpEnd,
        int maximumContainerEntries) {
        TiffEntry[] offsetsEntries = ifd.Entries.Where(entry => entry.Tag == offsetsTag).ToArray();
        TiffEntry[] byteCountEntries = ifd.Entries.Where(entry => entry.Tag == byteCountsTag).ToArray();
        if (offsetsEntries.Length == 0 && byteCountEntries.Length == 0) return false;
        if (offsetsEntries.Length != 1 || byteCountEntries.Length != 1) return true;
        TiffEntry offsets = offsetsEntries[0];
        TiffEntry byteCounts = byteCountEntries[0];
        if (offsets.Count != byteCounts.Count ||
            offsets.Count == 0 || offsets.Count > (ulong)maximumContainerEntries || offsets.Count > int.MaxValue ||
            !TryGetValueStorageRange(data, offsets, out int offsetsStorage, out _) ||
            !TryGetValueStorageRange(data, byteCounts, out int byteCountsStorage, out _)) return true;

        for (int index = 0; index < (int)offsets.Count; index++) {
            if (!TryReadUnsignedValue(data, offsets, offsetsStorage, index, out ulong referencedOffset) ||
                !TryReadUnsignedValue(data, byteCounts, byteCountsStorage, index, out ulong referencedLength) ||
                referencedOffset > (ulong)data.Length || referencedLength > (ulong)data.Length - referencedOffset) return true;
            ulong referencedEnd = referencedOffset + referencedLength;
            if (referencedOffset < (ulong)xmpEnd && (ulong)xmpOffset < referencedEnd) return true;
        }
        return false;
    }

    /// <summary>
    /// Current versions of the C2PA specification put the credential of a file with several directories alone into the last main one.
    /// Earlier versions used the first directory, which is also where it goes in a file that has no other.
    /// </summary>
    private static bool IsCredentialDirectory(byte[] data, List<TiffIfd> ifds, TiffIfd ifd) =>
        ReferenceEquals(ifd, ifds[0]) || ifd.Entries.Count == 1 && IsLastMainDirectory(data, ifds, ifd);

    /// <summary>
    /// Makes the directory in front of this one point to the one behind it. The chain is read from the output, because removal can
    /// already have shortened earlier directories. Returns false for a directory outside the main chain.
    /// </summary>
    private static bool TryUnlinkDirectory(byte[] data, byte[] output, List<TiffIfd> ifds, TiffIfd ifd, int maximumContainerEntries) {
        ulong Read(int offset, int size) => size switch {
            2 => OfficeProvenanceBinary.ReadUInt16(output, offset, ifd.LittleEndian),
            4 => OfficeProvenanceBinary.ReadUInt32(output, offset, ifd.LittleEndian),
            _ => OfficeProvenanceBinary.ReadUInt64(output, offset, ifd.LittleEndian)
        };
        int link = ifd.BigTiff ? 8 : 4;
        ulong precedingOffset = 0;
        for (int step = 0; step < ifds.Count; step++) {
            ulong next = Read(link, ifd.NextFieldSize);
            if (next == 0) return false;
            if (next == (ulong)ifd.Offset) {
                TiffIfd? preceding = ifds.Find(item => (ulong)item.Offset == precedingOffset);
                if (preceding != null && HasOverlappingIfdRewriteStorage(data, ifds, preceding, maximumContainerEntries)) {
                    throw new InvalidDataException("TIFF IFD rewrite overlaps retained value or image data.");
                }
                Buffer.BlockCopy(output, ifd.NextFieldOffset, output, link, ifd.NextFieldSize);
                return true;
            }
            precedingOffset = next;
            link = checked((int)next + ifd.CountFieldSize + (int)Read((int)next, ifd.CountFieldSize) * ifd.EntrySize);
        }
        return false;
    }

    /// <summary>Follows the links between the main directories, so a directory nested in another one does not count.</summary>
    private static bool IsLastMainDirectory(byte[] data, List<TiffIfd> ifds, TiffIfd ifd) {
        Dictionary<ulong, TiffIfd> byOffset = ifds.ToDictionary(static item => (ulong)item.Offset);
        TiffIfd current = ifds[0];
        for (int step = 0; step < ifds.Count; step++) {
            ulong next = current.BigTiff
                ? OfficeProvenanceBinary.ReadUInt64(data, current.NextFieldOffset, current.LittleEndian)
                : OfficeProvenanceBinary.ReadUInt32(data, current.NextFieldOffset, current.LittleEndian);
            if (next == 0) return ReferenceEquals(current, ifd);
            if (!byOffset.TryGetValue(next, out TiffIfd? following)) return false;
            current = following;
        }
        return false;
    }

    private static bool HasCompletePrimaryImage(byte[] data, TiffIfd ifd, OfficeProvenanceOptions options) {
        if (!TryReadSinglePositiveValue(data, ifd, ImageWidthTag) ||
            !TryReadSinglePositiveValue(data, ifd, ImageLengthTag)) return false;

        int imageDataRepresentations = 0;
        TiffEntry? stripOffsets = null;
        TiffEntry? stripByteCounts = null;
        foreach ((ushort offsetsTag, ushort byteCountsTag) in new[] {
            (StripOffsetsTag, StripByteCountsTag),
            (TileOffsetsTag, TileByteCountsTag),
            (JpegInterchangeFormatTag, JpegInterchangeFormatLengthTag)
        }) {
            TiffEntry[] offsetsEntries = ifd.Entries.Where(entry => entry.Tag == offsetsTag).ToArray();
            TiffEntry[] byteCountEntries = ifd.Entries.Where(entry => entry.Tag == byteCountsTag).ToArray();
            if (offsetsEntries.Length == 0 && byteCountEntries.Length == 0) continue;
            if (offsetsEntries.Length != 1 || byteCountEntries.Length != 1 ||
                !HasValidReferencedImageData(data, offsetsEntries[0], byteCountEntries[0], options.MaxContainerEntries)) return false;
            if (offsetsTag == StripOffsetsTag) {
                stripOffsets = offsetsEntries[0];
                stripByteCounts = byteCountEntries[0];
            }
            imageDataRepresentations++;
        }
        return imageDataRepresentations == 1 &&
            (stripOffsets == null || HasValidSupportedStripPayload(data, ifd, stripOffsets, stripByteCounts!, options));
    }

    private static bool HasValidSupportedStripPayload(
        byte[] data,
        TiffIfd ifd,
        TiffEntry stripOffsets,
        TiffEntry stripByteCounts,
        OfficeProvenanceOptions options) {
        if (!TryReadOptionalSingleValue(data, ifd, CompressionTag, 1, out ulong compression) ||
            !TryReadOptionalSingleValue(data, ifd, PhotometricInterpretationTag, 2, out ulong photometric) ||
            !TryReadOptionalSingleValue(data, ifd, RowsPerStripTag, 0, out ulong rowsPerStrip) ||
            !TryReadOptionalSingleValue(data, ifd, SamplesPerPixelTag, 0, out ulong samplesPerPixel)) return false;
        if (compression is not (1 or 5 or 8 or 32946 or 32773)) return true;

        ulong baseSamples = photometric switch {
            0 or 1 or 3 => 1,
            2 => 3,
            5 => 4,
            _ => 0
        };
        if (baseSamples == 0) return true;
        if (!TryReadSinglePositiveUnsignedValue(data, ifd, ImageWidthTag, out ulong width) ||
            !TryReadSinglePositiveUnsignedValue(data, ifd, ImageLengthTag, out ulong height)) return false;
        if (rowsPerStrip == 0) rowsPerStrip = height;
        if (samplesPerPixel == 0) samplesPerPixel = baseSamples;
        if (samplesPerPixel != baseSamples && samplesPerPixel != baseSamples + 1) return true;

        TiffEntry[] bitsEntries = ifd.Entries.Where(entry => entry.Tag == BitsPerSampleTag).ToArray();
        if (bitsEntries.Length != 1 || bitsEntries[0].Type != ShortType || bitsEntries[0].Count != samplesPerPixel ||
            !TryGetValueStorageRange(data, bitsEntries[0], out int bitsStorage, out _)) return true;
        for (int index = 0; index < (int)samplesPerPixel; index++) {
            if (!TryReadUnsignedValue(data, bitsEntries[0], bitsStorage, index, out ulong bits) || bits != 8) return true;
        }

        ulong expectedStripCount = (height + rowsPerStrip - 1) / rowsPerStrip;
        if (stripOffsets.Count != expectedStripCount || stripByteCounts.Count != expectedStripCount ||
            expectedStripCount > int.MaxValue ||
            !TryGetValueStorageRange(data, stripOffsets, out int offsetsStorage, out _) ||
            !TryGetValueStorageRange(data, stripByteCounts, out int byteCountsStorage, out _)) return false;

        ulong totalDecodedBytes = 0;
        for (int index = 0; index < (int)expectedStripCount; index++) {
            ulong rowStart = (ulong)index * rowsPerStrip;
            ulong rows = Math.Min(rowsPerStrip, height - rowStart);
            if (width > ulong.MaxValue / samplesPerPixel || width * samplesPerPixel > ulong.MaxValue / rows) return false;
            ulong expectedBytes = rows * width * samplesPerPixel;
            if (expectedBytes == 0 || expectedBytes > int.MaxValue ||
                expectedBytes > (ulong)options.MaxExpandedContainerBytes ||
                totalDecodedBytes > (ulong)options.MaxExpandedContainerBytes - expectedBytes) {
                throw OfficeProvenanceLimitException.Create("MaxExpandedContainerBytes", options.MaxExpandedContainerBytes, "TIFF decoded pixel data exceeds the configured expanded-container limit.");
            }
            totalDecodedBytes += expectedBytes;
            if (!TryReadUnsignedValue(data, stripOffsets, offsetsStorage, index, out ulong offset) ||
                !TryReadUnsignedValue(data, stripByteCounts, byteCountsStorage, index, out ulong count) ||
                offset > int.MaxValue || count > int.MaxValue ||
                !OfficeTiffCodec.TryValidateStripPayload(
                    data,
                    (int)offset,
                    (int)count,
                    (int)compression,
                    (int)expectedBytes,
                    options.CancellationToken)) return false;
        }
        return true;
    }

    private static bool TryReadOptionalSingleValue(
        byte[] data,
        TiffIfd ifd,
        ushort tag,
        ulong defaultValue,
        out ulong value) {
        value = 0;
        TiffEntry[] entries = ifd.Entries.Where(entry => entry.Tag == tag).ToArray();
        if (entries.Length == 0) {
            value = defaultValue;
            return true;
        }
        return entries.Length == 1 && entries[0].Count == 1 &&
            TryGetValueStorageRange(data, entries[0], out int storageOffset, out _) &&
            TryReadUnsignedValue(data, entries[0], storageOffset, 0, out value);
    }

    private static bool TryReadSinglePositiveUnsignedValue(byte[] data, TiffIfd ifd, ushort tag, out ulong value) {
        value = 0;
        TiffEntry[] entries = ifd.Entries.Where(entry => entry.Tag == tag).ToArray();
        return entries.Length == 1 && entries[0].Count == 1 &&
            TryGetValueStorageRange(data, entries[0], out int storageOffset, out _) &&
            TryReadUnsignedValue(data, entries[0], storageOffset, 0, out value) && value > 0;
    }

    private static bool TryReadSinglePositiveValue(byte[] data, TiffIfd ifd, ushort tag) {
        TiffEntry[] entries = ifd.Entries.Where(entry => entry.Tag == tag).ToArray();
        return entries.Length == 1 && entries[0].Count == 1 &&
            TryGetValueStorageRange(data, entries[0], out int storageOffset, out _) &&
            TryReadUnsignedValue(data, entries[0], storageOffset, 0, out ulong value) && value > 0;
    }

    private static bool HasValidReferencedImageData(
        byte[] data,
        TiffEntry offsets,
        TiffEntry byteCounts,
        int maximumContainerEntries) {
        if (offsets.Count != byteCounts.Count || offsets.Count == 0 ||
            offsets.Count > (ulong)maximumContainerEntries || offsets.Count > int.MaxValue ||
            !TryGetValueStorageRange(data, offsets, out int offsetsStorage, out _) ||
            !TryGetValueStorageRange(data, byteCounts, out int byteCountsStorage, out _)) return false;

        for (int index = 0; index < (int)offsets.Count; index++) {
            if (!TryReadUnsignedValue(data, offsets, offsetsStorage, index, out ulong referencedOffset) ||
                !TryReadUnsignedValue(data, byteCounts, byteCountsStorage, index, out ulong referencedLength) ||
                referencedLength == 0 || referencedOffset >= (ulong)data.Length ||
                referencedLength > (ulong)data.Length - referencedOffset) return false;
        }
        return true;
    }

    /// <summary>Reads the Exif IFD pointer at its declared width, so a four-byte pointer inside an eight-byte BigTIFF slot reads correctly.</summary>
    private static bool TryReadExifIfdPointer(byte[] data, TiffEntry entry, bool bigTiff, out ulong offset) {
        offset = 0;
        return IsValidSubIfdPointerType(entry.Type, bigTiff) && entry.Count == 1 &&
            TryGetValueStorageRange(data, entry, out int storage, out _) &&
            TryReadUnsignedValue(data, entry, storage, 0, out offset);
    }

    private static bool TryReadUnsignedValue(
        byte[] data,
        TiffEntry entry,
        int storageOffset,
        int index,
        out ulong value) {
        value = 0;
        int elementSize = GetElementSize(entry.Type);
        if (elementSize == 0 || entry.Count > int.MaxValue || index < 0 || index >= (int)entry.Count) return false;
        int offset = checked(storageOffset + index * elementSize);
        if (offset > data.Length - elementSize) return false;
        switch (entry.Type) {
            case 3:
                value = OfficeProvenanceBinary.ReadUInt16(data, offset, entry.LittleEndian);
                return true;
            case 4:
            case 13:
                value = OfficeProvenanceBinary.ReadUInt32(data, offset, entry.LittleEndian);
                return true;
            case 16:
            case 18:
                value = OfficeProvenanceBinary.ReadUInt64(data, offset, entry.LittleEndian);
                return true;
            default:
                return false;
        }
    }

    private static bool TryGetValueStorageRange(byte[] data, TiffEntry entry, out int offset, out int length) {
        offset = length = 0;
        int elementSize = GetElementSize(entry.Type);
        if (elementSize == 0 || entry.Count == 0 || entry.Count > (ulong)(int.MaxValue / elementSize)) return false;
        length = (int)entry.Count * elementSize;
        if (length <= entry.InlineSize) {
            offset = entry.Offset + (entry.InlineSize == 8 ? 12 : 8);
            return offset <= data.Length - length;
        }
        if (length > data.Length || entry.ValueOrOffset > int.MaxValue || entry.ValueOrOffset > (ulong)(data.Length - length)) return false;
        offset = (int)entry.ValueOrOffset;
        return true;
    }

    private static int GetElementSize(ushort type) => type switch {
        1 or 2 or 6 or 7 => 1,
        3 or 8 => 2,
        4 or 9 or 11 or 13 => 4,
        5 or 10 or 12 or 16 or 17 or 18 => 8,
        _ => 0
    };

    private static bool HasValidEntryStorage(byte[] data, IEnumerable<TiffIfd> ifds) {
        foreach (TiffEntry entry in ifds.SelectMany(static ifd => ifd.Entries)) {
            int elementSize = GetElementSize(entry.Type);
            if (elementSize == 0 || entry.Count > (ulong)(int.MaxValue / elementSize)) return false;
            int length = (int)entry.Count * elementSize;
            if (length <= entry.InlineSize) continue;
            if (entry.ValueOrOffset > int.MaxValue || length > data.Length ||
                entry.ValueOrOffset > (ulong)(data.Length - length)) return false;
        }
        return true;
    }

    private static void WriteEntryCount(byte[] output, TiffEntry entry, ulong count) {
        if (entry.InlineSize == 8) OfficeProvenanceBinary.WriteUInt64(output, entry.Offset + 4, count, entry.LittleEndian);
        else OfficeProvenanceBinary.WriteUInt32(output, entry.Offset + 4, checked((uint)count), entry.LittleEndian);
    }

    private static List<TiffIfd> ReadIfds(byte[] data, OfficeProvenanceOptions options, bool followExifIfd = false, bool followLinkedIfds = true) {
        if (data.Length < 8) throw new InvalidDataException("TIFF header is truncated.");
        bool littleEndian;
        if (data[0] == (byte)'I' && data[1] == (byte)'I') littleEndian = true;
        else if (data[0] == (byte)'M' && data[1] == (byte)'M') littleEndian = false;
        else throw new InvalidDataException("TIFF byte-order marker is invalid.");

        ushort version = OfficeProvenanceBinary.ReadUInt16(data, 2, littleEndian);
        bool bigTiff = version == 43;
        ulong nextOffset;
        if (version == 42) {
            nextOffset = OfficeProvenanceBinary.ReadUInt32(data, 4, littleEndian);
        } else if (bigTiff) {
            if (data.Length < 16 || OfficeProvenanceBinary.ReadUInt16(data, 4, littleEndian) != 8 ||
                OfficeProvenanceBinary.ReadUInt16(data, 6, littleEndian) != 0) throw new InvalidDataException("BigTIFF header is invalid.");
            nextOffset = OfficeProvenanceBinary.ReadUInt64(data, 8, littleEndian);
        } else {
            throw new InvalidDataException("TIFF version is not supported.");
        }

        int countFieldSize = bigTiff ? 8 : 2;
        int entrySize = bigTiff ? 20 : 12;
        int nextFieldSize = bigTiff ? 8 : 4;
        var visited = new HashSet<ulong>();
        var result = new List<TiffIfd>();
        int totalStructuralEntries = 0;
        var pendingOffsets = new Queue<ulong>();
        // Every offset ever queued, so a pointer check does not search the queue.
        var scheduledOffsets = new HashSet<ulong>();
        int scheduledIfds = 0;
        EnqueueIfdOffset(nextOffset, pendingOffsets, scheduledOffsets, ref scheduledIfds, options.MaxContainerEntries);
        while (pendingOffsets.Count > 0) {
            ulong currentOffset = pendingOffsets.Dequeue();
            if (!visited.Add(currentOffset)) {
                throw new InvalidDataException("TIFF IFD references contain a cycle or duplicate reachable directory.");
            }
            if (totalStructuralEntries >= options.MaxContainerEntries) {
                throw OfficeProvenanceLimitException.Create("MaxContainerEntries", options.MaxContainerEntries, "TIFF IFDs exceed the configured container-entry limit.");
            }
            totalStructuralEntries++;
            if (currentOffset > int.MaxValue || currentOffset > (ulong)(data.Length - countFieldSize)) throw new InvalidDataException("TIFF IFD offset exceeds the asset bounds.");
            int ifdOffset = (int)currentOffset;
            ulong countValue = bigTiff
                ? OfficeProvenanceBinary.ReadUInt64(data, ifdOffset, littleEndian)
                : OfficeProvenanceBinary.ReadUInt16(data, ifdOffset, littleEndian);
            if (countValue > int.MaxValue) throw new InvalidDataException("TIFF IFD entry count exceeds the supported limit.");
            int count = (int)countValue;
            if (count > options.MaxContainerEntries - totalStructuralEntries) {
                throw OfficeProvenanceLimitException.Create("MaxContainerEntries", options.MaxContainerEntries, "TIFF IFD entries exceed the configured container-entry limit.");
            }
            totalStructuralEntries += count;
            long tableEndValue = (long)ifdOffset + countFieldSize + (long)count * entrySize + nextFieldSize;
            if (tableEndValue > data.Length) throw new InvalidDataException("TIFF IFD table exceeds the asset bounds.");
            int entriesOffset = ifdOffset + countFieldSize;
            var entries = new List<TiffEntry>(count);
            bool tagsAreSorted = true;
            ushort previousTag = 0;
            for (int index = 0; index < count; index++) {
                int entryOffset = entriesOffset + index * entrySize;
                ushort tag = OfficeProvenanceBinary.ReadUInt16(data, entryOffset, littleEndian);
                if (index != 0 && tag <= previousTag) tagsAreSorted = false;
                previousTag = tag;
                ushort type = OfficeProvenanceBinary.ReadUInt16(data, entryOffset + 2, littleEndian);
                ulong valueCount = bigTiff
                    ? OfficeProvenanceBinary.ReadUInt64(data, entryOffset + 4, littleEndian)
                    : OfficeProvenanceBinary.ReadUInt32(data, entryOffset + 4, littleEndian);
                ulong valueOrOffset = bigTiff
                    ? OfficeProvenanceBinary.ReadUInt64(data, entryOffset + 12, littleEndian)
                    : OfficeProvenanceBinary.ReadUInt32(data, entryOffset + 8, littleEndian);
                entries.Add(new TiffEntry(entryOffset, tag, type, valueCount, valueOrOffset, bigTiff ? 8 : 4, littleEndian));
            }
            int nextFieldOffset = entriesOffset + count * entrySize;
            ulong linkedOffset = bigTiff
                ? OfficeProvenanceBinary.ReadUInt64(data, nextFieldOffset, littleEndian)
                : OfficeProvenanceBinary.ReadUInt32(data, nextFieldOffset, littleEndian);
            result.Add(new TiffIfd(ifdOffset, entriesOffset, nextFieldOffset, countFieldSize, entrySize, nextFieldSize, littleEndian, bigTiff, tagsAreSorted, entries));
            if (followLinkedIfds) EnqueueIfdOffset(linkedOffset, pendingOffsets, scheduledOffsets, ref scheduledIfds, options.MaxContainerEntries);
            foreach (TiffEntry subIfds in followLinkedIfds ? entries.Where(static entry => entry.Tag == SubIfdsTag) : Enumerable.Empty<TiffEntry>()) {
                if (subIfds.Count > (ulong)options.MaxContainerEntries) {
                    throw OfficeProvenanceLimitException.Create("MaxContainerEntries", options.MaxContainerEntries, "TIFF SubIFD references exceed the configured container-entry limit.");
                }
                if (!IsValidSubIfdPointerType(subIfds.Type, bigTiff) || subIfds.Count > int.MaxValue ||
                    !TryGetValueStorageRange(data, subIfds, out int storageOffset, out _)) {
                    throw new InvalidDataException("TIFF SubIFD references are malformed.");
                }
                for (int index = 0; index < (int)subIfds.Count; index++) {
                    if (!TryReadUnsignedValue(data, subIfds, storageOffset, index, out ulong subIfdOffset)) {
                        throw new InvalidDataException("TIFF SubIFD references are malformed.");
                    }
                    EnqueueIfdOffset(subIfdOffset, pendingOffsets, scheduledOffsets, ref scheduledIfds, options.MaxContainerEntries);
                }
            }
            if (followExifIfd) {
                // The Exif, GPS and Interoperability IFDs are read too: their values can share storage with a field that removal
                // clears. A pointer to a directory that is already scheduled is not followed twice.
                foreach (TiffEntry pointer in entries.Where(static entry => entry.Tag is ExifIfdTag or GpsIfdTag or InteroperabilityIfdTag)) {
                    if (TryReadExifIfdPointer(data, pointer, bigTiff, out ulong pointerOffset) && pointerOffset != 0 &&
                        !scheduledOffsets.Contains(pointerOffset)) {
                        EnqueueIfdOffset(pointerOffset, pendingOffsets, scheduledOffsets, ref scheduledIfds, options.MaxContainerEntries);
                    }
                }
            }
        }
        return result;
    }

    private static bool IsValidSubIfdPointerType(ushort type, bool bigTiff) =>
        type is LongType or IfdType || bigTiff && (type is Long8Type or Ifd8Type);

    private static void EnqueueIfdOffset(
        ulong offset,
        Queue<ulong> pending,
        HashSet<ulong> scheduledOffsets,
        ref int scheduledIfds,
        int maximumContainerEntries) {
        if (offset == 0) return;
        if (scheduledIfds >= maximumContainerEntries) {
            throw OfficeProvenanceLimitException.Create("MaxContainerEntries", maximumContainerEntries, "TIFF IFD references exceed the configured container-entry limit.");
        }
        scheduledIfds++;
        pending.Enqueue(offset);
        scheduledOffsets.Add(offset);
    }

    private static bool TryGetPayload(byte[] data, TiffEntry entry, long maximumBytes, out int offset, out int length) {
        offset = length = 0;
        if (entry.Count == 0 || entry.Count > (ulong)maximumBytes || entry.Count > int.MaxValue) return false;
        length = (int)entry.Count;
        if (length > data.Length) return false;
        if (length <= entry.InlineSize) {
            offset = entry.Offset + (entry.InlineSize == 8 ? 12 : 8);
            return offset <= data.Length - length;
        }
        if (entry.ValueOrOffset > int.MaxValue || entry.ValueOrOffset > (ulong)(data.Length - length)) return false;
        offset = (int)entry.ValueOrOffset;
        return true;
    }

    private static void RewriteIfd(byte[] output, TiffIfd ifd, List<TiffEntry> retained) {
        if (ifd.BigTiff) OfficeProvenanceBinary.WriteUInt64(output, ifd.Offset, (ulong)retained.Count, ifd.LittleEndian);
        else OfficeProvenanceBinary.WriteUInt16(output, ifd.Offset, (ushort)retained.Count, ifd.LittleEndian);
        int target = ifd.EntriesOffset;
        foreach (TiffEntry entry in retained) {
            Buffer.BlockCopy(output, entry.Offset, output, target, ifd.EntrySize);
            target += ifd.EntrySize;
        }
        Buffer.BlockCopy(output, ifd.NextFieldOffset, output, target, ifd.NextFieldSize);
        target += ifd.NextFieldSize;
        int oldEnd = ifd.NextFieldOffset + ifd.NextFieldSize;
        Array.Clear(output, target, oldEnd - target);
    }

    private sealed class TiffEntry {
        internal TiffEntry(int offset, ushort tag, ushort type, ulong count, ulong valueOrOffset, int inlineSize, bool littleEndian) {
            Offset = offset; Tag = tag; Type = type; Count = count; ValueOrOffset = valueOrOffset; InlineSize = inlineSize; LittleEndian = littleEndian;
        }
        internal int Offset { get; }
        internal ushort Tag { get; }
        internal ushort Type { get; }
        internal ulong Count { get; }
        internal ulong ValueOrOffset { get; }
        internal int InlineSize { get; }
        internal bool LittleEndian { get; }
    }

    private sealed class TiffIfd {
        internal TiffIfd(int offset, int entriesOffset, int nextFieldOffset, int countFieldSize, int entrySize, int nextFieldSize,
            bool littleEndian, bool bigTiff, bool tagsAreSorted, List<TiffEntry> entries) {
            Offset = offset; EntriesOffset = entriesOffset; NextFieldOffset = nextFieldOffset; CountFieldSize = countFieldSize;
            EntrySize = entrySize; NextFieldSize = nextFieldSize; LittleEndian = littleEndian; BigTiff = bigTiff; TagsAreSorted = tagsAreSorted; Entries = entries;
        }
        internal int Offset { get; }
        internal int EntriesOffset { get; }
        internal int NextFieldOffset { get; }
        internal int CountFieldSize { get; }
        internal int EntrySize { get; }
        internal int NextFieldSize { get; }
        internal bool LittleEndian { get; }
        internal bool BigTiff { get; }
        internal bool TagsAreSorted { get; }
        internal List<TiffEntry> Entries { get; }
    }
}
