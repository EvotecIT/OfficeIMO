using System.Text;

namespace OfficeIMO.Provenance;

/// <summary>One box of an ISO base media file (HEIC, AVIF, MP4), with offsets from the start of the file.</summary>
internal readonly struct OfficeIsoMediaBox {
    internal OfficeIsoMediaBox(string type, long offset, long dataOffset, long endOffset) {
        Type = type; Offset = offset; DataOffset = dataOffset; EndOffset = endOffset;
    }
    internal string Type { get; }
    internal long Offset { get; }
    internal long DataOffset { get; }
    internal long EndOffset { get; }
}

/// <summary>One C2PA <c>uuid</c> box.</summary>
internal sealed class OfficeIsoMediaCredential {
    internal OfficeIsoMediaCredential(OfficeIsoMediaBox box, string purpose, long contentOffset) {
        Box = box; Purpose = purpose; ContentOffset = contentOffset;
    }
    internal OfficeIsoMediaBox Box { get; }
    internal string Purpose { get; }
    /// <summary>First byte behind the purpose and, for a store, behind the offset field that precedes it.</summary>
    internal long ContentOffset { get; }
    /// <summary>Whether the box only carries hashes for a part of the file.</summary>
    internal bool IsAuxiliary => Purpose == "merkle";
    /// <summary>Whether other content of the file is, or can be, stored in the same bytes.</summary>
    internal bool IsShared { get; set; }
    /// <summary>The store with any padding behind it. Null for auxiliary boxes and when the size exceeds the limit.</summary>
    internal byte[]? Content { get; set; }
    /// <summary>Length of the store itself within the content.</summary>
    internal int StoreLength { get; set; }
}

/// <summary>
/// Reads the box structure and the C2PA boxes of ISO base media files from a seekable stream. Media data is skipped, so the size
/// of a video does not matter.
/// </summary>
internal static class OfficeProvenanceIsoMedia {
    private const int UserTypeLength = 16;

    /// <summary>C2PA Technical Specification 2.2, A.5.1.1.</summary>
    internal static readonly byte[] C2paUserType = {
        0xD8, 0xFE, 0xC3, 0xD6, 0x1B, 0x0E, 0x48, 0x3C, 0x92, 0x97, 0x58, 0x28, 0x87, 0x7E, 0xC4, 0x81
    };

    /// <summary>Recognizes the container from its first bytes: AVIF, HEIC, or MP4 for all other media.</summary>
    internal static OfficeProvenanceAssetFormat DetectFormat(byte[] data) {
        OfficeProvenanceAssetFormat picture = OfficeProvenanceHeif.DetectFormat(data);
        if (picture != OfficeProvenanceAssetFormat.Unknown) return picture;
        // Parts of a video that is split across files start with "styp".
        return data.Length >= 16 && (OfficeProvenanceBinary.MatchesAscii(data, 4, "ftyp") || OfficeProvenanceBinary.MatchesAscii(data, 4, "styp"))
            ? OfficeProvenanceAssetFormat.Mp4 : OfficeProvenanceAssetFormat.Unknown;
    }

    /// <summary>Recognizes the container of a seekable stream and returns to its start.</summary>
    internal static OfficeProvenanceAssetFormat DetectFormat(Stream stream) {
        byte[] start = Read(stream, 0, (int)Math.Min(4096, stream.Length), CancellationToken.None);
        stream.Position = 0;
        return DetectFormat(start);
    }

    /// <summary>Lists the boxes that fill a range of the file. Throws when they do not fill it exactly.</summary>
    internal static List<OfficeIsoMediaBox> ReadBoxes(Stream stream, long start, long end, int maximum, CancellationToken cancellationToken) {
        var boxes = new List<OfficeIsoMediaBox>();
        for (long offset = start; offset < end;) {
            cancellationToken.ThrowIfCancellationRequested();
            if (boxes.Count >= maximum) {
                throw OfficeProvenanceLimitException.Create("MaxContainerEntries", maximum, "The media file exceeds the configured container-entry limit.");
            }
            if (end - offset < 8) throw new InvalidDataException("The media file contains a truncated box.");
            byte[] header = Read(stream, offset, (int)Math.Min(16, end - offset), cancellationToken);
            ulong length = OfficeProvenanceBinary.ReadUInt32(header, 0, littleEndian: false);
            int headerLength = 8;
            if (length == 1 && header.Length == 16) {
                length = OfficeProvenanceBinary.ReadUInt64(header, 8, littleEndian: false);
                headerLength = 16;
            } else if (length == 0) {
                length = (ulong)(end - offset); // The last box can leave its size open.
            }
            if (length < (ulong)headerLength || length > (ulong)(end - offset)) throw new InvalidDataException("The media file contains a truncated or invalid box.");
            string type = new string(new[] { (char)header[4], (char)header[5], (char)header[6], (char)header[7] });
            boxes.Add(new OfficeIsoMediaBox(type, offset, offset + headerLength, offset + (long)length));
            offset += (long)length;
        }
        return boxes;
    }

    /// <summary>Where the boxes inside a box start. The metadata box begins with a version field, except in QuickTime files.</summary>
    internal static long GetChildOffset(Stream stream, OfficeIsoMediaBox box, CancellationToken cancellationToken) => box.DataOffset + (box.Type == "meta" && box.EndOffset - box.DataOffset >= 8 &&
        !OfficeProvenanceBinary.MatchesAscii(Read(stream, box.DataOffset, 8, cancellationToken), 4, "hdlr") ? 4 : 0);

    /// <summary>Whether a box is a C2PA box.</summary>
    internal static bool IsCredential(Stream stream, OfficeIsoMediaBox box, CancellationToken cancellationToken) => box.Type == "uuid" && box.EndOffset - box.DataOffset >= UserTypeLength &&
        OfficeProvenanceBinary.HasPrefix(Read(stream, box.DataOffset, UserTypeLength, cancellationToken), C2paUserType);

    /// <summary>Finds the C2PA boxes among the top-level boxes.</summary>
    /// <param name="stream">The file.</param>
    /// <param name="boxes">Its top-level boxes.</param>
    /// <param name="options">Limits.</param>
    /// <param name="overlapsContent">Whether other content of the file is stored in a byte range, when the caller knows.</param>
    /// <param name="valid">False when there is anything but one readable store, or an original store followed by its update.</param>
    internal static List<OfficeIsoMediaCredential> ReadCredentials(
        Stream stream, IReadOnlyList<OfficeIsoMediaBox> boxes, OfficeProvenanceOptions options, Func<long, long, bool>? overlapsContent, out bool valid) {
        var found = new List<OfficeIsoMediaCredential>();
        var purposes = new List<string>();
        long firstMedia = long.MaxValue, storeBytes = 0;
        valid = true;
        foreach (OfficeIsoMediaBox box in boxes) {
            options.CancellationToken.ThrowIfCancellationRequested();
            if (box.Type is "mdat" or "moov" or "moof") firstMedia = Math.Min(firstMedia, box.Offset);
            if (box.Type != "uuid" || box.EndOffset - box.DataOffset < UserTypeLength) continue;
            byte[] start = Read(stream, box.DataOffset, (int)Math.Min(UserTypeLength + 4 + 16 + 16, box.EndOffset - box.DataOffset), options.CancellationToken);
            if (!OfficeProvenanceBinary.HasPrefix(start, C2paUserType)) continue;
            int cursor = Math.Min(UserTypeLength + 4, start.Length);
            bool wellFormed = start.Length > cursor && OfficeProvenanceBinary.ReadUInt32(start, UserTypeLength, littleEndian: false) == 0;
            int terminator = Array.IndexOf(start, (byte)0, cursor, Math.Min(start.Length - cursor, 16));
            string purpose = terminator < 0 ? string.Empty : Encoding.ASCII.GetString(start, cursor, terminator - cursor);
            bool shared = overlapsContent?.Invoke(box.Offset, box.EndOffset) == true;
            valid &= wellFormed && !shared;
            int content = terminator < 0 ? (int)Math.Min(box.EndOffset - box.DataOffset, int.MaxValue) : terminator + 1;
            // A store follows an eight-byte file offset of the first auxiliary box.
            if (purpose != "merkle" && !OfficeProvenanceBinary.MatchesAscii(start, content + 4, "jumb")) content += 8;
            var credential = new OfficeIsoMediaCredential(box, purpose, Math.Min(box.DataOffset + content, box.EndOffset)) { IsShared = shared };
            found.Add(credential);
            if (credential.IsAuxiliary) continue;
            purposes.Add(purpose);
            // A file has at most an original store and its update, so more than two full stores are never read into memory.
            storeBytes += box.EndOffset - credential.ContentOffset;
            if (storeBytes > 2L * options.MaxManifestBytes) {
                throw OfficeProvenanceLimitException.Create("MaxManifestBytes", options.MaxManifestBytes, "The C2PA manifest stores of the media file exceed the configured manifest limit.");
            }
            valid &= purpose == "update" ? box.EndOffset == stream.Length : box.Offset < firstMedia;
            valid &= ReadStore(stream, credential, options);
        }
        valid &= purposes.SequenceEqual(new[] { "manifest" }) || purposes.SequenceEqual(new[] { "original", "update" });
        return found;
    }

    private static bool ReadStore(Stream stream, OfficeIsoMediaCredential credential, OfficeProvenanceOptions options) {
        long available = credential.Box.EndOffset - credential.ContentOffset;
        if (available > options.MaxManifestBytes) {
            throw OfficeProvenanceLimitException.Create("MaxManifestBytes", options.MaxManifestBytes, "C2PA manifest store exceeds the configured manifest limit.");
        }
        byte[] content = credential.Content = Read(stream, credential.ContentOffset, checked((int)available), options.CancellationToken);
        credential.StoreLength = content.Length;
        if (!OfficeC2paManifestStore.TryReadBox(content, 0, content.Length, out _, out ulong length, out string type) || type != "jumb") return false;
        credential.StoreLength = (int)Math.Min(length, (ulong)content.Length);
        return OfficeC2paManifestStore.IsValid(content, 0, credential.StoreLength, options.MaxManifestBytes, options.MaxContainerEntries, out _);
    }

    /// <summary>Adds the credentials to a report. Hashes without a store are reported as a malformed credential.</summary>
    internal static void Report(string name, IReadOnlyList<OfficeIsoMediaCredential> credentials, bool valid, OfficeProvenanceOptions options, OfficeProvenanceContext context) {
        bool hasStore = credentials.Any(static credential => !credential.IsAuxiliary);
        foreach (OfficeIsoMediaCredential credential in hasStore ? credentials.Where(static credential => !credential.IsAuxiliary) : credentials.Take(1)) {
            OfficeIsoMediaBox box = credential.Box;
            byte[]? content = credential.Content;
            context.Add(new OfficeProvenanceEvidence(OfficeProvenanceCarrierKind.C2paManifest, $"{name}/uuid-C2PA@{box.Offset}", valid, credential.StoreLength)
                .WithManifest(valid && content != null ? OfficeC2paManifestStore.TryDescribe(content, 0, credential.StoreLength) : null)
                // Only pictures need the carrier's place: the binding of other media goes by boxes.
                .WithStore(box.EndOffset > int.MaxValue
                    ? OfficeC2paStoreLocation.Create(options, content, 0, 0)
                    : OfficeC2paStoreLocation.Create(options, content, (int)box.Offset, (int)(box.EndOffset - box.Offset))));
        }
    }

    /// <summary>Inspects an MP4, MOV or other media file without reading its audio and video data.</summary>
    internal static void Inspect(Stream stream, OfficeProvenanceOptions options, OfficeProvenanceContext context) {
        List<OfficeIsoMediaBox> boxes = ReadBoxes(stream, 0, stream.Length, options.MaxContainerEntries, options.CancellationToken);
        List<OfficeIsoMediaCredential> credentials = ReadCredentials(stream, boxes, options, overlapsContent: null, out bool valid);
        Report("MP4", credentials, valid && boxes[0].Type == "ftyp" && boxes.Count(static box => box.Type == "ftyp") == 1, options, context);
    }

    internal static byte[] Read(Stream stream, long offset, int count, CancellationToken cancellationToken) {
        var data = new byte[count];
        stream.Position = offset;
        OfficeProvenanceBinary.ReadExactly(stream, data, 0, count, cancellationToken);
        return data;
    }
}
