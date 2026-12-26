using OfficeIMO.Drawing;

namespace OfficeIMO.Provenance;

/// <summary>
/// Labels in AVIF and HEIF/HEIC pictures: C2PA <c>uuid</c> boxes, XMP items and EXIF items. The container is read by
/// <see cref="OfficeHeifMetadataReader"/>. Removal never moves picture data: metadata is rewritten inside the bytes it already
/// occupies, a C2PA box between other boxes becomes an empty <c>free</c> box, and one at the end of the file is cut off. Item
/// locations and movie sample tables, which hold absolute file offsets, therefore stay correct.
/// </summary>
internal static class OfficeProvenanceHeif {
    private const int BoxHeaderLength = 8;

    /// <summary>Identifies still pictures and picture sequences from the file-type brands; other media in this container are not matched.</summary>
    internal static OfficeProvenanceAssetFormat DetectFormat(byte[] data) {
        if (data.Length < 16 || !OfficeProvenanceBinary.MatchesAscii(data, 4, "ftyp")) return OfficeProvenanceAssetFormat.Unknown;
        uint length = OfficeProvenanceBinary.ReadUInt32(data, 0, littleEndian: false);
        // A size of 1 puts the real size in eight more bytes, and 0 means the rest of the file.
        int start = length == 1 ? 16 : BoxHeaderLength;
        ulong size = length == 1 ? OfficeProvenanceBinary.ReadUInt64(data, 8, littleEndian: false) : length == 0 ? ulong.MaxValue : length;
        int end = (int)Math.Min(size, (ulong)Math.Min(data.Length, 4096));
        bool heif = false;
        for (int offset = start; offset <= end - 4; offset += 4) {
            if (offset == start + 4) continue; // Minor version.
            string brand = System.Text.Encoding.ASCII.GetString(data, offset, 4);
            if (brand is "avif" or "avis") return OfficeProvenanceAssetFormat.Avif;
            heif |= brand is "heic" or "heix" or "heim" or "heis" or "hevc" or "hevx" or "hevm" or "hevs" or "mif1" or "mif2" or "msf1";
        }
        return heif ? OfficeProvenanceAssetFormat.Heic : OfficeProvenanceAssetFormat.Unknown;
    }

    internal static void Inspect(byte[] data, OfficeProvenanceOptions options, OfficeProvenanceContext context) {
        HeifFile file = Read(data, options);
        if (file.Info == null) context.Diagnostics.Add("The picture's item structure could not be read, so its EXIF and XMP were not inspected.");
        OfficeProvenanceIsoMedia.Report(file.Name, file.Credentials, file.CredentialsAreValid, options, context);
        foreach (MetadataItem item in file.MetadataItems) {
            string location = Location(file, item);
            ThrowIfTooLarge(item, options);
            if (!item.IsReadable) {
                context.Diagnostics.Add($"{location} is encoded, protected or outside the file and was not inspected.");
                continue;
            }
            context.ReserveExpandedBytes(item.Length, "The picture's EXIF and XMP exceed the configured expanded-byte limit.");
            byte[] payload = ReadItem(data, item);
            if (item.IsXmp) {
                OfficeProvenanceXmp.Inspect(payload, options, context, location, item.IsEditable);
            } else if (TryGetTiff(payload, out int tiffOffset)) {
                OfficeProvenanceTiff.InspectGeneratorFields(CopyFrom(payload, tiffOffset), options, context, location, item.IsEditable);
            }
        }
    }

    internal static byte[] Remove(byte[] data, OfficeProvenanceRemovalOptions options, List<OfficeProvenanceChange> changes, out bool reserialized) {
        reserialized = false;
        byte[] output = OfficeProvenanceBinary.CloneForOutput(data, options.EffectiveMaxOutputBytes);
        HeifFile file = Read(data, options.Limits);
        byte[]? relocatedXmp = null;
        if (options.RemoveAiSourceMetadata) {
            foreach (MetadataItem item in file.MetadataItems) {
                ThrowIfTooLarge(item, options.Limits);
                // Bytes that another item uses, or outside the data boxes, are never written, not even when damaged labels may be removed.
                if (!item.IsReadable || !item.IsWritable) continue;
                byte[] payload = ReadItem(data, item);
                var itemChanges = new List<OfficeProvenanceChange>();
                byte[] cleaned;
                if (item.IsXmp) {
                    if (!OfficeProvenanceXmp.TryRemoveAiDeclarations(payload, options, Location(file, item), itemChanges, out cleaned, item.IsEditable)) continue;
                    if (cleaned.Length > payload.Length) {
                        // Writing the XML again can lengthen it. Only the picture's own XMP item can move to a new place.
                        if (item.ItemId != file.Info!.XmpItem?.ItemId || !CanWriteXmp(data, cleaned, options)) continue;
                        relocatedXmp = cleaned;
                        cleaned = payload;
                    }
                } else {
                    if (!TryGetTiff(payload, out int tiffOffset) || !OfficeProvenanceTiff.TryRemoveGeneratorFields(
                        CopyFrom(payload, tiffOffset), options, Location(file, item), itemChanges, item.IsEditable, out byte[] tiff)) continue;
                    cleaned = payload;
                    Buffer.BlockCopy(tiff, 0, cleaned, tiffOffset, tiff.Length);
                }
                WriteItem(output, item, cleaned);
                changes.AddRange(itemChanges);
                reserialized = true;
            }
        }

        if (options.RemoveC2paManifests && file.Credentials.Count > 0 && (file.CredentialsAreValid || !options.RequireStructurallyValidCarrier)) {
            int end = output.Length;
            bool hasStore = file.Credentials.Any(static credential => !credential.IsAuxiliary);
            foreach (OfficeIsoMediaCredential credential in Enumerable.Reverse(file.Credentials)) {
                // Never cleared or cut, not even when damaged credentials may be removed: the picture can be stored in these bytes.
                if (credential.IsShared) continue;
                int start = (int)credential.Box.Offset, length = (int)(credential.Box.EndOffset - credential.Box.Offset);
                bool atEnd = start + length == end;
                if (atEnd) end = start;
                else ClearBox(output, credential.Box);
                reserialized |= !atEnd;
                // Auxiliary hashes without the store they belong to are leftovers, reported once.
                if (hasStore ? !credential.IsAuxiliary : credential == file.Credentials[0]) {
                    changes.Add(new OfficeProvenanceChange(OfficeProvenanceCarrierKind.C2paManifest, $"{file.Name}/uuid-C2PA@{start}", atEnd ? length : 0));
                }
            }
            if (end < output.Length) Array.Resize(ref output, end);
        }

        if (relocatedXmp != null) {
            if (!OfficeHeifMetadataReader.TryWriteMetadata(output, new OfficeImageMetadata { XmpProfile = relocatedXmp },
                OfficeImageMetadataProfileKinds.Xmp, out byte[]? relocated, options.Limits.CancellationToken)) {
                throw new InvalidDataException("The cleaned XMP could not be written back to the picture.");
            }
            output = relocated!;
        }
        OfficeProvenanceBinary.EnsureOutputWithinLimit(output.LongLength, options.EffectiveMaxOutputBytes);
        return output;
    }

    /// <summary>
    /// The TIFF structure or XMP packet of every EXIF and XMP item that has content, for all pictures in the file. The content is
    /// null when the item cannot be read. Throws when the file's structure or limits prevent finding the items.
    /// </summary>
    internal static IEnumerable<(bool IsXmp, byte[]? Content)> ReadStoredMetadata(byte[] data, OfficeProvenanceOptions options) {
        long remainingBytes = options.MaxExpandedContainerBytes;
        foreach (MetadataItem item in ReadItems(data, options).MetadataItems) {
            if (!item.IsEmpty) yield return (item.IsXmp, ReadContent(data, item, ref remainingBytes));
        }
    }

    /// <summary>
    /// Replaces the content of stored EXIF and XMP items. <paramref name="edit"/> gets the TIFF structure or packet and returns the
    /// new one, or null to leave the item alone. Returns null, and changes nothing, when an item cannot be read or written.
    /// </summary>
    internal static byte[]? ReplaceStoredMetadata(byte[] data, OfficeProvenanceOptions options, Func<bool, byte[], byte[]?> edit) {
        HeifFile file = ReadItems(data, options);
        long remainingBytes = options.MaxExpandedContainerBytes;
        byte[] output = (byte[])data.Clone();
        var moved = new OfficeImageMetadata();
        OfficeImageMetadataProfileKinds movedKinds = OfficeImageMetadataProfileKinds.None;
        foreach (MetadataItem item in file.MetadataItems) {
            if (item.IsEmpty) continue;
            byte[]? content = ReadContent(data, item, ref remainingBytes);
            if (content == null) return null;
            byte[]? replacement = edit(item.IsXmp, content);
            if (replacement == null) continue;
            byte[] payload = replacement;
            if (!item.IsXmp) {
                // The TIFF header follows its offset directly.
                payload = new byte[replacement.Length + 4];
                Buffer.BlockCopy(replacement, 0, payload, 4, replacement.Length);
            }
            if (item.IsEditable && payload.Length <= item.Length) {
                WriteItem(output, item, payload);
            } else if (item.IsXmp && item.ItemId == file.Info!.XmpItem?.ItemId) {
                moved.XmpProfile = replacement;
                movedKinds |= OfficeImageMetadataProfileKinds.Xmp;
            } else if (!item.IsXmp && item.ItemId == file.Info!.ExifItem?.ItemId) {
                moved.ExifProfile = replacement;
                movedKinds |= OfficeImageMetadataProfileKinds.Exif;
            } else {
                return null;
            }
        }
        if (movedKinds == OfficeImageMetadataProfileKinds.None) return output;
        return OfficeHeifMetadataReader.TryWriteMetadata(output, moved, movedKinds, out byte[]? relocated, options.CancellationToken) ? relocated : null;
    }

    private static HeifFile ReadItems(byte[] data, OfficeProvenanceOptions options) {
        HeifFile file = Read(data, options);
        return file.Info != null ? file : throw new InvalidDataException("The picture's item structure could not be read.");
    }

    /// <summary>Reads an item within a budget, because many items can name the same bytes.</summary>
    private static byte[]? ReadContent(byte[] data, MetadataItem item, ref long remainingBytes) {
        if (!item.IsReadable || item.Length > remainingBytes) return null;
        remainingBytes -= item.Length;
        byte[] payload = ReadItem(data, item);
        if (item.IsXmp) return payload;
        return TryGetTiff(payload, out int offset) ? CopyFrom(payload, offset) : null;
    }

    private static void ThrowIfTooLarge(MetadataItem item, OfficeProvenanceOptions options) {
        if (item.IsTooLarge) {
            throw OfficeProvenanceLimitException.Create("MaxManifestBytes", options.MaxManifestBytes, "The picture's EXIF or XMP exceeds the configured metadata limit.");
        }
    }

    private static bool CanWriteXmp(byte[] data, byte[] packet, OfficeProvenanceRemovalOptions options) =>
        OfficeHeifMetadataReader.TryWriteMetadata(data, new OfficeImageMetadata { XmpProfile = packet },
            OfficeImageMetadataProfileKinds.Xmp, out _, options.Limits.CancellationToken);

    private static string Location(HeifFile file, MetadataItem item) => $"{file.Name}/item[{item.ItemId}]-{(item.IsXmp ? "XMP" : "Exif")}";

    private static HeifFile Read(byte[] data, OfficeProvenanceOptions options) {
        if (data.LongLength > OfficeRasterGuards.MaxEncodedBytes) {
            throw OfficeProvenanceLimitException.Create("MaxAssetBytes", OfficeRasterGuards.MaxEncodedBytes, "The AVIF or HEIF picture is larger than the supported encoded size.");
        }
        if (!OfficeHeifMetadataReader.TryReadTopLevelBoxes(data, out IReadOnlyList<OfficeHeifFileBox> boxes, options.CancellationToken)) {
            throw new InvalidDataException("The AVIF or HEIF picture contains a truncated or invalid box.");
        }
        if (boxes.Count > options.MaxContainerEntries) {
            throw OfficeProvenanceLimitException.Create("MaxContainerEntries", options.MaxContainerEntries, "The AVIF or HEIF picture exceeds the configured container-entry limit.");
        }
        OfficeHeifMetadataReader.TryReadInfo(data, out OfficeHeifImageInfo? info, options.CancellationToken);
        var file = new HeifFile(DetectFormat(data) == OfficeProvenanceAssetFormat.Avif ? "AVIF" : "HEIF", info);

        // Every byte range an item is stored in, sorted so that overlaps with an edited range are found quickly.
        var ranges = new List<ItemRange>();
        if (info != null) {
            foreach (OfficeHeifItemInfo item in info.Items) {
                if (item.Location == null || !item.Location.IsFileBacked && !item.Location.IsItemDataBoxBacked) continue;
                foreach (OfficeHeifItemExtentInfo extent in item.Location.Extents) {
                    if (extent.Length > 0) ranges.Add(new ItemRange(item.ItemId, extent.Offset, (long)extent.Offset + extent.Length));
                }
            }
            if (ranges.Count > options.MaxContainerEntries) {
                throw OfficeProvenanceLimitException.Create("MaxContainerEntries", options.MaxContainerEntries, "The AVIF or HEIF picture exceeds the configured container-entry limit.");
            }
            ranges.Sort(static (left, right) => left.Start.CompareTo(right.Start));
        }
        var index = new RangeIndex(ranges);
        bool validFile = boxes[0].Type == "ftyp" && boxes.Count(static box => box.Type == "ftyp") == 1 &&
            boxes.Count(static box => box.Type == "meta") == 1 && info?.PrimaryItem != null;
        ReadC2paBoxes(data, boxes, index, options, validFile, file);
        if (info != null) ReadMetadataItems(data, boxes, OfficeHeifMetadataReader.FindItemDataBox(data, options.CancellationToken), index, options, validFile, file);
        return file;
    }

    private static void ReadC2paBoxes(byte[] data, IReadOnlyList<OfficeHeifFileBox> boxes, RangeIndex ranges, OfficeProvenanceOptions options, bool validFile, HeifFile file) {
        // Without a readable item structure it is unknown which bytes the picture uses.
        bool unknown = file.Info == null && boxes.Any(static box => box.Type == "meta");
        using var stream = new MemoryStream(data, writable: false);
        file.Credentials.AddRange(OfficeProvenanceIsoMedia.ReadCredentials(stream,
            boxes.Select(static box => new OfficeIsoMediaBox(box.Type, box.Offset, box.DataOffset, box.EndOffset)).ToList(), options,
            (start, end) => unknown || ranges.Overlaps(start, end, exceptItem: null), out bool valid));
        file.CredentialsAreValid = valid && validFile;
    }

    private static void ReadMetadataItems(byte[] data, IReadOnlyList<OfficeHeifFileBox> boxes, OfficeHeifFileBox? itemData, RangeIndex ranges, OfficeProvenanceOptions options, bool validFile, HeifFile file) {
        foreach (OfficeHeifItemInfo item in file.Info!.Items) {
            options.CancellationToken.ThrowIfCancellationRequested();
            if (!item.HasExif && !item.HasXmp) continue;
            OfficeHeifItemLocationInfo? location = item.Location;
            bool readable = location != null && item.ItemProtectionIndex == 0 && string.IsNullOrEmpty(item.ContentEncoding) &&
                (location.IsFileBacked || location.IsItemDataBoxBacked) && location.Extents.Count > 0 &&
                location.Extents.All(extent => extent.Offset >= 0 && extent.Length >= 0 && extent.Offset <= data.Length - extent.Length);
            long length = location?.Extents.Sum(static extent => (long)extent.Length) ?? 0;
            bool tooLarge = readable && length > options.MaxManifestBytes;
            readable &= !tooLarge;
            // An edit must stay inside the box that stores item data and must not touch bytes another item uses, or another part of this one.
            bool writable = readable && location!.Extents.All(extent => extent.Length == 0 ||
                !ranges.Overlaps(extent.Offset, (long)extent.Offset + extent.Length, item.ItemId) &&
                (location.IsFileBacked ? boxes.Any(box => box.Type == "mdat" && Contains(box, extent)) : itemData is OfficeHeifFileBox box && Contains(box, extent)));
            file.MetadataItems.Add(new MetadataItem(item.ItemId, item.HasXmp, readable, writable, writable && validFile, tooLarge, location != null && location.Extents.Count > 0 && length == 0, length, location?.Extents ?? Array.Empty<OfficeHeifItemExtentInfo>()));
        }
    }

    private static bool Contains(OfficeHeifFileBox box, OfficeHeifItemExtentInfo extent) =>
        extent.Offset >= box.DataOffset && (long)extent.Offset + extent.Length <= box.EndOffset;

    /// <summary>Turns a box into free space of the same size, which readers skip.</summary>
    private static void ClearBox(byte[] data, OfficeIsoMediaBox box) {
        System.Text.Encoding.ASCII.GetBytes("free").CopyTo(data, (int)box.Offset + 4);
        Array.Clear(data, (int)box.DataOffset, (int)(box.EndOffset - box.DataOffset));
    }

    /// <summary>Finds the TIFF structure of an EXIF item, which starts with the TIFF header's offset (ISO/IEC 23008-12, A.2.1).</summary>
    private static bool TryGetTiff(byte[] payload, out int offset) {
        offset = 0;
        if (payload.Length < 12) return false;
        if (IsTiffHeader(payload, 0)) return true; // Written without the offset by some producers.
        if (OfficeProvenanceBinary.MatchesAscii(payload, 0, "Exif\0\0")) { // The JPEG form, also without the offset.
            offset = 6;
            return payload.Length >= 14 && IsTiffHeader(payload, offset);
        }
        uint declared = OfficeProvenanceBinary.ReadUInt32(payload, 0, littleEndian: false);
        if (declared > (uint)(payload.Length - 12)) return false;
        offset = 4 + (int)declared;
        return IsTiffHeader(payload, offset);
    }

    private static bool IsTiffHeader(byte[] data, int offset) =>
        OfficeProvenanceBinary.MatchesAscii(data, offset, "II*\0") || OfficeProvenanceBinary.MatchesAscii(data, offset, "MM\0*");

    private static byte[] CopyFrom(byte[] source, int offset) {
        var copy = new byte[source.Length - offset];
        Buffer.BlockCopy(source, offset, copy, 0, copy.Length);
        return copy;
    }

    private static byte[] ReadItem(byte[] data, MetadataItem item) {
        var payload = new byte[item.Length];
        int position = 0;
        foreach (OfficeHeifItemExtentInfo extent in item.Extents) {
            Buffer.BlockCopy(data, extent.Offset, payload, position, extent.Length);
            position += extent.Length;
        }
        return payload;
    }

    /// <summary>Writes a payload into the item's own storage and fills what is left with spaces, which XMP allows as padding.</summary>
    private static void WriteItem(byte[] data, MetadataItem item, byte[] payload) {
        int position = 0;
        foreach (OfficeHeifItemExtentInfo extent in item.Extents) {
            int count = Math.Min(extent.Length, payload.Length - position);
            Buffer.BlockCopy(payload, position, data, extent.Offset, count);
            for (int index = count; index < extent.Length; index++) data[extent.Offset + index] = 0x20;
            position += count;
        }
    }

    private sealed class HeifFile {
        internal HeifFile(string name, OfficeHeifImageInfo? info) { Name = name; Info = info; }
        internal string Name { get; }
        internal OfficeHeifImageInfo? Info { get; }
        internal List<OfficeIsoMediaCredential> Credentials { get; } = new List<OfficeIsoMediaCredential>();
        internal bool CredentialsAreValid { get; set; }
        internal List<MetadataItem> MetadataItems { get; } = new List<MetadataItem>();
    }

    private sealed class MetadataItem {
        internal MetadataItem(uint itemId, bool isXmp, bool isReadable, bool isWritable, bool isEditable, bool isTooLarge, bool isEmpty, long length,
            IReadOnlyList<OfficeHeifItemExtentInfo> extents) {
            IsWritable = isWritable; IsTooLarge = isTooLarge; IsEmpty = isEmpty; Length = length;
            ItemId = itemId; IsXmp = isXmp; IsReadable = isReadable; IsEditable = isEditable; Extents = extents;
        }
        internal uint ItemId { get; }
        internal bool IsXmp { get; }
        internal bool IsReadable { get; }
        internal bool IsWritable { get; }
        internal bool IsEditable { get; }
        internal bool IsTooLarge { get; }
        internal bool IsEmpty { get; }
        internal long Length { get; }
        internal IReadOnlyList<OfficeHeifItemExtentInfo> Extents { get; }
    }

    private readonly struct ItemRange {
        internal ItemRange(uint itemId, long start, long end) { ItemId = itemId; Start = start; End = end; }
        internal uint ItemId { get; }
        internal long Start { get; }
        internal long End { get; }
    }

    /// <summary>Item byte ranges sorted by start, with the furthest end seen so far, so a lookup stops early.</summary>
    private sealed class RangeIndex {
        private readonly List<ItemRange> _ranges;
        private readonly long[] _furthestEnds;

        internal RangeIndex(List<ItemRange> ranges) {
            _ranges = ranges;
            _furthestEnds = new long[ranges.Count];
            long furthest = 0;
            for (int index = 0; index < ranges.Count; index++) _furthestEnds[index] = furthest = Math.Max(furthest, ranges[index].End);
        }

        /// <summary>
        /// Whether any item stores data in the range. The range of <paramref name="exceptItem"/> itself is allowed once, so an item
        /// that lists the same bytes twice still counts as an overlap.
        /// </summary>
        internal bool Overlaps(long start, long end, uint? exceptItem) {
            int low = 0, high = _ranges.Count;
            while (low < high) {
                int middle = low + (high - low) / 2;
                if (_ranges[middle].Start < end) low = middle + 1;
                else high = middle;
            }
            bool allowed = exceptItem.HasValue;
            for (int index = low - 1; index >= 0 && _furthestEnds[index] > start; index--) {
                ItemRange range = _ranges[index];
                if (range.End <= start) continue;
                if (allowed && range.ItemId == exceptItem && range.Start == start && range.End == end) {
                    allowed = false;
                    continue;
                }
                return true;
            }
            return false;
        }
    }
}
