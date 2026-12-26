namespace OfficeIMO.Drawing;

public sealed partial class OfficeImageMetadata {
    private static byte[] RemoveTiffProfiles(byte[] input, OfficeImageMetadataProfileKinds kinds, CancellationToken token, out OfficeImageMetadataProfileKinds present, long additionallyRetainedBytes = 0L) {
        OfficeImageMetadataProfileKinds found = OfficeImageMetadataProfileKinds.None;
        byte[] result = RewriteTiffPages(input, metadata => {
            if (metadata.HasExifProfile) found |= OfficeImageMetadataProfileKinds.Exif;
            if (metadata._xmp != null) found |= OfficeImageMetadataProfileKinds.Xmp;
            if (metadata._icc != null) found |= OfficeImageMetadataProfileKinds.Icc;
            if (metadata._iptc != null) found |= OfficeImageMetadataProfileKinds.Iptc;
            if ((kinds & ~OfficeImageMetadataProfileKinds.C2pa) == OfficeImageMetadataProfileKinds.None) return null;
            if ((kinds & OfficeImageMetadataProfileKinds.Exif) != 0) metadata.ClearExif();
            if ((kinds & OfficeImageMetadataProfileKinds.Xmp) != 0) metadata._xmp = null;
            if ((kinds & OfficeImageMetadataProfileKinds.Icc) != 0) metadata._icc = null;
            if ((kinds & OfficeImageMetadataProfileKinds.Iptc) != 0) metadata._iptc = null;
            return metadata;
        }, token, preserveDensity: (kinds & OfficeImageMetadataProfileKinds.Exif) == 0, additionallyRetainedBytes);
        present = found;
        return result;
    }

    /// <summary>Reads the metadata of every page. The main image of a BigTIFF is the only one read.</summary>
    internal static List<OfficeImageMetadata> ReadTiffPages(byte[] input, CancellationToken token) {
        if (OfficeTiffCodec.IsBigTiff(input)) return new List<OfficeImageMetadata> { Read(input, token) };
        List<int> pages = FindTiffPages(input, token);
        if (pages.Count > 1 && input.LongLength * 2L > OfficeRasterGuards.MaxDecodedBytes) throw new FormatException("TIFF metadata reading exceeds the managed working-set limit.");
        byte[] working = pages.Count > 1 ? (byte[])input.Clone() : input;
        var result = new List<OfficeImageMetadata>(pages.Count);
        long retained = input.LongLength;
        foreach (int page in pages) {
            token.ThrowIfCancellationRequested();
            if (pages.Count > 1) OfficeExifProfileCodec.Write(working, 4, (uint)page, 4, input[0] == 73);
            var metadata = new OfficeImageMetadata();
            ReadTiffProfiles(working, metadata, token, retained);
            retained = checked(retained + metadata.RetainedProfileBytes);
            result.Add(metadata);
        }
        return result;
    }

    /// <summary>
    /// Whether a TIFF or BigTIFF has metadata that <see cref="ReadTiffPages"/> does not list: in SubIFDs, in a directory that follows an
    /// EXIF directory, behind a pointer the parser does not follow, or on a later page of a BigTIFF. Linked images without metadata, such
    /// as the levels of a pyramid, do not count.
    /// </summary>
    internal static bool HasUnlistedTiffMetadata(byte[] input, CancellationToken token) {
        bool little = input[0] == 73, big = OfficeTiffCodec.IsBigTiff(input);
        int countSize = big ? 8 : 2, wordSize = big ? 8 : 4, entrySize = big ? 20 : 12;
        var seen = new HashSet<int>();
        // Listed directories are only searched for links. The fields of the others are checked as well.
        var pending = new Stack<(int Offset, OfficeExifDirectory Kind, bool Listed)>();
        Add(ReadAt(big ? 8 : 4, wordSize), OfficeExifDirectory.Image, listed: true);
        while (pending.Count > 0) {
            token.ThrowIfCancellationRequested();
            (int directory, OfficeExifDirectory kind, bool listed) = pending.Pop();
            ulong count = ReadAt(directory, countSize);
            if (count > (ulong)(input.Length / entrySize)) throw new FormatException("A TIFF directory is out of range.");
            long entry = (long)directory + countSize;
            var followed = new HashSet<ushort>(); // The parser reads the first link of a kind and skips repeated ones.
            for (ulong index = 0; index < count; index++, entry += entrySize) {
                if ((index & 255) == 0) token.ThrowIfCancellationRequested();
                var id = (ushort)ReadAt(entry, 2);
                var type = (int)ReadAt(entry + 2, 2);
                ulong values = ReadAt(entry + 4, wordSize);
                bool exif = kind == OfficeExifDirectory.Image && id is (34665 or 34853) || kind == OfficeExifDirectory.Exif && id == 40965;
                if (id == 330 || exif || type is 13 or 18) {
                    OfficeExifDirectory child = !exif ? OfficeExifDirectory.Image : id == 34665 ? OfficeExifDirectory.Exif :
                        id == 34853 ? OfficeExifDirectory.Gps : OfficeExifDirectory.Interoperability;
                    int size = type is 16 or 18 ? 8 : type is 4 or 13 ? 4 : throw new FormatException("A TIFF directory link has an unsupported type.");
                    if (values > (ulong)(input.Length / size)) throw new FormatException("A TIFF directory link is out of range.");
                    long at = entry + 4 + wordSize;
                    if (values * (ulong)size > (ulong)wordSize) at = ToOffset(ReadAt(at, wordSize));
                    bool read = listed && exif && followed.Add(id) && values == 1 && type != 13 && type != 18;
                    for (ulong value = 0; value < values; value++) {
                        if ((value & 255) == 0) token.ThrowIfCancellationRequested();
                        Add(ReadAt(at + (long)value * size, size), child, read);
                    }
                } else if (!listed && (kind != OfficeExifDirectory.Image || OfficeExifProfileCodec.IsTiffMetadataTag(id) && id is not (274 or 282 or 283 or 296 or 34675))) {
                    return true;
                }
            }
            Add(ReadAt(entry, wordSize), kind, listed && kind == OfficeExifDirectory.Image && !big);
        }
        return false;

        void Add(ulong offset, OfficeExifDirectory kind, bool listed) {
            if (offset == 0 || !seen.Add(ToOffset(offset))) return;
            if (seen.Count > 4096) throw new FormatException("A TIFF links too many directories.");
            pending.Push(((int)offset, kind, listed));
        }

        int ToOffset(ulong offset) => offset < (ulong)input.Length ? (int)offset : throw new FormatException("A TIFF offset is out of range.");

        ulong ReadAt(long offset, int size) => offset <= input.Length - size
            ? OfficeExifProfileCodec.Read(input, (int)offset, size, little)
            : throw new FormatException("A TIFF directory is out of range.");
    }

    private static List<int> FindTiffPages(byte[] input, CancellationToken token) {
        bool little = input[0] == 73; var pages = new List<int>(); var seen = new HashSet<int>(); ulong next = OfficeExifProfileCodec.Read(input, 4, 4, little);
        while (next != 0) {
            token.ThrowIfCancellationRequested();
            if (next > (ulong)input.Length - 6) throw new FormatException("A TIFF page link is out of range.");
            int at = (int)next;
            if (!seen.Add(at) || pages.Count >= 1024) throw new FormatException("TIFF page chain is cyclic or too long."); pages.Add(at);
            long end = at + 2L + (long)OfficeExifProfileCodec.Read(input, at, 2, little) * 12;
            if (end > input.Length - 4) throw new FormatException("A TIFF page directory is out of range.");
            next = OfficeExifProfileCodec.Read(input, (int)end, 4, little);
        }
        return pages;
    }

    /// <summary>Rewrites the metadata of every page. <paramref name="edit"/> returns the new metadata of a page, or null to leave the page alone.</summary>
    internal static byte[] RewriteTiffPages(byte[] input, Func<OfficeImageMetadata, OfficeImageMetadata?> edit, CancellationToken token, bool preserveDensity = true, long additionallyRetainedBytes = 0L) {
        ThrowIfBigTiff(input);
        // Work from the last page to the first so every rewritten next-IFD link points at its final page.
        if (!OfficeTiffStructureValidator.TryValidate(input, 0, input.Length, token)) throw new FormatException("TIFF metadata is structurally invalid.");
        bool little = input[0] == 73; List<int> pages = FindTiffPages(input, token);
        List<(long Start, long Length)> pixelRanges = OfficeTiffPixelRanges.Read(input, token, additionallyRetainedBytes);
        if (checked(input.LongLength * 2L + additionallyRetainedBytes + OfficeTiffPixelRanges.RetainedBytes(pixelRanges) + OfficeTiffPixelRanges.PlanningBytes) > OfficeRasterGuards.MaxDecodedBytes) throw new ArgumentException("TIFF metadata rewriting exceeds the managed working-set limit.");
        // Pages can share bytes, and erasing a value of one page must not change what an earlier page keeps.
        List<OfficeImageMetadata>? originals = pages.Count > 1 ? ReadTiffPages(input, token) : null;
        if (originals != null) foreach (OfficeImageMetadata page in originals) additionallyRetainedBytes = checked(additionallyRetainedBytes + page.RetainedProfileBytes);
        byte[] working = (byte[])input.Clone(); uint next = 0;
        for (int index = pages.Count - 1; index >= 0; index--) {
            token.ThrowIfCancellationRequested(); OfficeExifProfileCodec.Write(working, 4, (uint)pages[index], 4, little);
            int originalCount = (int)OfficeExifProfileCodec.Read(working, pages[index], 2, little);
            OfficeExifProfileCodec.Write(working, pages[index] + 2 + originalCount * 12, next, 4, little);
            var metadata = new OfficeImageMetadata(); ReadTiffProfiles(working, metadata, token, checked(input.LongLength + additionallyRetainedBytes + OfficeTiffPixelRanges.RetainedBytes(pixelRanges)));
            byte[]? xmp = metadata._xmp, icc = metadata._icc, iptc = metadata._iptc;
            IReadOnlyList<OfficeExifValue> values = originals != null ? metadata.ExifValues : Array.Empty<OfficeExifValue>();
            OfficeImageMetadata? edited = edit(metadata);
            if (originals != null) {
                OfficeImageMetadata original = originals[index], kept = edited ?? metadata;
                if (kept._xmp != null && !SameBytes(xmp, original._xmp) || kept._icc != null && !SameBytes(icc, original._icc) || kept._iptc != null && !SameBytes(iptc, original._iptc) ||
                    !SameKeptValues(values, original, kept, preserveDensity, token)) {
                    throw new FormatException("TIFF pages share metadata bytes and cannot be edited safely.");
                }
            }
            if (edited == null) { next = (uint)pages[index]; continue; }
            working = RewriteTiff(working, edited, token, pixelRanges, preserveDensity, additionallyRetainedBytes: checked(input.LongLength + additionallyRetainedBytes));
            uint rewrittenIfd = (uint)OfficeExifProfileCodec.Read(working, 4, 4, little);
            int entries = (int)OfficeExifProfileCodec.Read(working, (int)rewrittenIfd, 2, little);
            OfficeExifProfileCodec.Write(working, checked((int)rewrittenIfd + 2 + entries * 12), next, 4, little); next = rewrittenIfd;
        }
        OfficeExifProfileCodec.Write(working, 4, next, 4, little);
        if (!OfficeTiffStructureValidator.TryValidate(working, 0, working.Length, token)) throw new FormatException("Rewritten TIFF metadata is structurally invalid.");
        return working;
    }

    private static bool SameKeptValues(IReadOnlyList<OfficeExifValue> values, OfficeImageMetadata original, OfficeImageMetadata kept, bool keepsDensity, CancellationToken token) {
        var keptTags = new HashSet<OfficeExifTag>(kept.ExifValues.Select(value => value.Tag));
        if (keepsDensity) keptTags.UnionWith(new[] { OfficeExifTag.XResolution, OfficeExifTag.YResolution, OfficeExifTag.ResolutionUnit });
        var originals = new Dictionary<OfficeExifTag, OfficeExifValue>();
        foreach (OfficeExifValue value in original.ExifValues) originals[value.Tag] = value;
        return values.All(value => !keptTags.Contains(value.Tag) || originals.TryGetValue(value.Tag, out OfficeExifValue? first) &&
            value.EncodeValue(true, out _, token).AsSpan().SequenceEqual(first.EncodeValue(true, out _, token)));
    }

    private static bool SameBytes(byte[]? first, byte[]? second) =>
        first == null || second == null ? first == second : first.AsSpan().SequenceEqual(second);
}
