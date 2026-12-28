namespace OfficeIMO.Drawing;

internal static partial class OfficeTiffCodec {
    private const int ExifDirectoryTag = 34665, GpsDirectoryTag = 34853, InteroperabilityDirectoryTag = 40965;

    internal static bool IsBigTiff(byte[]? encodedBytes) => !IsTiff(encodedBytes) && IsTiffOrBigTiff(encodedBytes);

    /// <summary>
    /// Copies the first page's profiles, density, orientation and color tags from a BigTIFF file into a small classic TIFF, so that the
    /// metadata readers need one directory layout and apply their own limits to each profile. Returns null when the directory is damaged or
    /// the copy does not fit in the working memory next to the file and the memory the caller already holds.
    /// </summary>
    internal static byte[]? CreateClassicMetadata(byte[] bigTiff, long retainedBytes, CancellationToken cancellationToken) {
        try {
            var layout = new TiffLayout(bigTiff);
            if (!TryCollectMetadata(bigTiff, layout, layout.FirstDirectory, parentTag: 0, cancellationToken, out List<MetadataValue> values)) return null;
            long length = MeasureDirectory(values) + 8L;
            if (length > OfficeRasterGuards.MaxDecodedBytes - bigTiff.LongLength - retainedBytes) return null;
            var output = new byte[(int)length];
            Buffer.BlockCopy(bigTiff, 0, output, 0, 2);
            OfficeExifProfileCodec.Write(output, 2, 42, 2, layout.LittleEndian);
            OfficeExifProfileCodec.Write(output, 4, 8, 4, layout.LittleEndian);
            WriteDirectory(bigTiff, output, 8, values, layout.LittleEndian);
            return output;
        } catch (FormatException) {
            return null;
        } catch (OverflowException) {
            return null;
        }
    }

    /// <summary>Locates one tag of a BigTIFF file's first page without copying any value.</summary>
    internal static bool TryFindBigTiffTag(byte[] bigTiff, int tag, CancellationToken cancellationToken, out int type, out int count, out int valueOffset) =>
        TryFindTag(bigTiff, tag, 0, cancellationToken, out type, out count, out valueOffset);

    /// <summary>Finds a tag of one zero-based page of a classic or BigTIFF file.</summary>
    internal static bool TryFindTag(byte[] tiff, int tag, int pageIndex, CancellationToken cancellationToken, out int type, out int count, out int valueOffset) {
        type = count = valueOffset = 0;
        try {
            var layout = new TiffLayout(tiff);
            int directory = layout.FirstDirectory;
            // The page was decoded before, so its position is bounded; a damaged chain ends at the page limit.
            for (int page = 0; page < pageIndex; page++) {
                if (page >= MaximumIfdCount || directory == 0 || !layout.TryReadDirectory(directory, cancellationToken, out _, out directory)) return false;
            }
            if (!layout.TryReadDirectory(directory, cancellationToken, out Dictionary<int, TiffEntry> entries, out _) ||
                !entries.TryGetValue(tag, out TiffEntry entry)) return false;
            type = entry.Type;
            count = entry.Count;
            valueOffset = entry.ValueOffset;
            return true;
        } catch (FormatException) {
            return false;
        } catch (OverflowException) {
            return false;
        }
    }

    /// <summary>Lists the tags of the first page of a classic or BigTIFF file. Returns false when its directory is damaged.</summary>
    internal static bool TryReadFirstDirectoryTags(byte[] data, CancellationToken cancellationToken, out IReadOnlyCollection<int> tags, out bool hasMoreDirectories) {
        tags = Array.Empty<int>();
        hasMoreDirectories = false;
        try {
            var layout = new TiffLayout(data);
            if (!layout.TryReadDirectory(layout.FirstDirectory, cancellationToken, out Dictionary<int, TiffEntry> entries, out int next, pagesOnly: false)) return false;
            tags = entries.Keys;
            hasMoreDirectories = next != 0;
            return true;
        } catch (FormatException) {
            return false;
        } catch (OverflowException) {
            return false;
        }
    }

    /// <summary>Reads a single-number tag of a BigTIFF file's first page in any integer type the decoder accepts.</summary>
    internal static bool TryReadBigTiffScalar(byte[] bigTiff, int tag, CancellationToken cancellationToken, out int value) {
        value = 0;
        try {
            var layout = new TiffLayout(bigTiff);
            if (!layout.TryReadDirectory(layout.FirstDirectory, cancellationToken, out Dictionary<int, TiffEntry> entries, out _) ||
                !TryReadValues(bigTiff, entries, tag, layout.LittleEndian, 1, cancellationToken, out int[] values)) return false;
            value = values[0];
            return true;
        } catch (FormatException) {
            return false;
        } catch (OverflowException) {
            return false;
        }
    }

    private static bool TryCollectMetadata(byte[] data, TiffLayout layout, int directory, int parentTag, CancellationToken cancellationToken,
        out List<MetadataValue> values) {
        values = new List<MetadataValue>();
        if (!layout.TryReadDirectory(directory, cancellationToken, out Dictionary<int, TiffEntry> entries, out _, allowEmpty: parentTag != 0)) return false;
        foreach (KeyValuePair<int, TiffEntry> pair in entries.OrderBy(pair => pair.Key)) {
            int tag = pair.Key;
            TiffEntry entry = pair.Value;
            bool isDirectory = parentTag == 0 && (tag == ExifDirectoryTag || tag == GpsDirectoryTag) ||
                parentTag == ExifDirectoryTag && tag == InteroperabilityDirectoryTag;
            if (isDirectory) {
                if (entry.Count != 1 || entry.Type != 4 && entry.Type != 13 && entry.Type != 16 && entry.Type != 18) continue;
                ulong child = entry.Type == 4 || entry.Type == 13
                    ? ReadUInt32(data, entry.ValueOffset, layout.LittleEndian)
                    : ReadUInt64(data, entry.ValueOffset, layout.LittleEndian);
                if (child == 0) continue;
                if (child > int.MaxValue || !TryCollectMetadata(data, layout, (int)child, tag, cancellationToken, out List<MetadataValue> nested)) return false;
                values.Add(new MetadataValue(tag, entry, 0, nested));
                continue;
            }
            // The decoder accepts wider integers here than the metadata readers, which expect the SHORT of the specification.
            if (parentTag == 0 && (tag == 262 || tag == 274 || tag == 277 || tag == 296) &&
                TryReadValues(data, entries, tag, layout.LittleEndian, 1, cancellationToken, out int[] scalar) && scalar[0] <= ushort.MaxValue) {
                values.Add(new MetadataValue(tag, new TiffEntry(3, 1, 0), 2, null, scalar[0]));
                continue;
            }
            // Pixel locations and nested pictures have no meaning outside the original file.
            bool wanted = parentTag == 0
                ? tag == 258 || tag == 262 || tag == 277 || OfficeExifProfileCodec.IsTiffMetadataTag((ushort)tag) || OfficeImageMetadataInspector.IsUnappliedTiffColorTag(tag)
                : tag != 330 && tag != 513 && tag != 514 && tag != ExifDirectoryTag && tag != GpsDirectoryTag && tag != InteroperabilityDirectoryTag;
            if (wanted && entry.Type <= 12) {
                values.Add(new MetadataValue(tag, entry, checked(entry.Count * OfficeTiffStructureValidator.GetTypeSize((ushort)entry.Type)), null));
            }
        }
        return true;
    }

    private static long MeasureDirectory(List<MetadataValue> values) {
        long length = 6L + values.Count * 12L;
        foreach (MetadataValue value in values) {
            if (value.Directory != null) length += MeasureDirectory(value.Directory);
            else if (value.Length > 4) length += value.Length + (value.Length & 1);
        }
        return length;
    }

    /// <summary>Writes a directory followed by its longer values and nested directories, and returns the position after them.</summary>
    private static int WriteDirectory(byte[] data, byte[] output, int offset, List<MetadataValue> values, bool littleEndian) {
        OfficeExifProfileCodec.Write(output, offset, (uint)values.Count, 2, littleEndian);
        int entry = offset + 2, next = offset + 6 + values.Count * 12;
        foreach (MetadataValue value in values) {
            OfficeExifProfileCodec.Write(output, entry, (uint)value.Tag, 2, littleEndian);
            OfficeExifProfileCodec.Write(output, entry + 2, value.Directory != null ? 4U : (uint)value.Entry.Type, 2, littleEndian);
            OfficeExifProfileCodec.Write(output, entry + 4, (uint)value.Entry.Count, 4, littleEndian);
            if (value.Scalar is int scalar) {
                OfficeExifProfileCodec.Write(output, entry + 8, (uint)scalar, 2, littleEndian);
            } else if (value.Directory == null && value.Length <= 4) {
                Buffer.BlockCopy(data, value.Entry.ValueOffset, output, entry + 8, value.Length);
            } else {
                OfficeExifProfileCodec.Write(output, entry + 8, (uint)next, 4, littleEndian);
                if (value.Directory != null) next = WriteDirectory(data, output, next, value.Directory, littleEndian);
                else {
                    Buffer.BlockCopy(data, value.Entry.ValueOffset, output, next, value.Length);
                    next += value.Length + (value.Length & 1);
                }
            }
            entry += 12;
        }
        return next;
    }

    private readonly struct MetadataValue {
        internal MetadataValue(int tag, TiffEntry entry, int length, List<MetadataValue>? directory, int? scalar = null) {
            Tag = tag;
            Entry = entry;
            Length = length;
            Directory = directory;
            Scalar = scalar;
        }

        internal int Tag { get; }
        internal TiffEntry Entry { get; }
        internal int Length { get; }
        internal List<MetadataValue>? Directory { get; }

        /// <summary>A number written as a SHORT instead of copying the stored value.</summary>
        internal int? Scalar { get; }
    }
}
