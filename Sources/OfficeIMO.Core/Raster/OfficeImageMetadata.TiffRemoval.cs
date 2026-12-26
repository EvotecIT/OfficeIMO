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

    private static List<int> FindTiffPages(byte[] input, CancellationToken token) {
        bool little = input[0] == 73; var pages = new List<int>(); var seen = new HashSet<int>(); int at = checked((int)OfficeExifProfileCodec.Read(input, 4, 4, little));
        while (at != 0) {
            token.ThrowIfCancellationRequested();
            if (!seen.Add(at) || pages.Count >= 1024) throw new FormatException("TIFF page chain is cyclic or too long."); pages.Add(at);
            int count = (int)OfficeExifProfileCodec.Read(input, at, 2, little); at = checked((int)OfficeExifProfileCodec.Read(input, at + 2 + count * 12, 4, little));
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
        byte[] working = (byte[])input.Clone(); uint next = 0;
        for (int index = pages.Count - 1; index >= 0; index--) {
            token.ThrowIfCancellationRequested(); OfficeExifProfileCodec.Write(working, 4, (uint)pages[index], 4, little);
            int originalCount = (int)OfficeExifProfileCodec.Read(working, pages[index], 2, little);
            OfficeExifProfileCodec.Write(working, pages[index] + 2 + originalCount * 12, next, 4, little);
            var metadata = new OfficeImageMetadata(); ReadTiffProfiles(working, metadata, token, checked(input.LongLength + additionallyRetainedBytes + OfficeTiffPixelRanges.RetainedBytes(pixelRanges)));
            if (edit(metadata) is not OfficeImageMetadata edited) { next = (uint)pages[index]; continue; }
            working = RewriteTiff(working, edited, token, pixelRanges, preserveDensity, additionallyRetainedBytes: checked(input.LongLength + additionallyRetainedBytes));
            uint rewrittenIfd = (uint)OfficeExifProfileCodec.Read(working, 4, 4, little);
            int entries = (int)OfficeExifProfileCodec.Read(working, (int)rewrittenIfd, 2, little);
            OfficeExifProfileCodec.Write(working, checked((int)rewrittenIfd + 2 + entries * 12), next, 4, little); next = rewrittenIfd;
        }
        OfficeExifProfileCodec.Write(working, 4, next, 4, little);
        if (!OfficeTiffStructureValidator.TryValidate(working, 0, working.Length, token)) throw new FormatException("Rewritten TIFF metadata is structurally invalid.");
        return working;
    }
}
