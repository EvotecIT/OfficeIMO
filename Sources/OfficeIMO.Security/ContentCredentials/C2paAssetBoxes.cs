using System.Text;
using OfficeIMO.Provenance;

namespace OfficeIMO.Security;

/// <summary>One named part of a file as the general box hash lists it.</summary>
internal readonly record struct C2paAssetBox(string Name, int Offset, int End);

/// <summary>Splits JPEG, PNG, GIF and WebP files into the boxes the C2PA specification names. Every byte belongs to a box or stops the reading.</summary>
internal static class C2paAssetBoxes {
    private const int MaximumBoxes = 65_536;

    /// <summary>Returns null when the format has no box binding here or the file does not divide cleanly.</summary>
    internal static List<C2paAssetBox>? Read(byte[] data, OfficeProvenanceAssetFormat format, int storeOffset, int storeLength, IReadOnlyList<object?> names) {
        bool allowTrailing = names.Contains("c2pa.after");
        var boxes = new List<C2paAssetBox>();
        int end = format switch {
            OfficeProvenanceAssetFormat.Jpeg => ReadJpeg(data, boxes, storeOffset, storeLength, allowTrailing ? Math.Max(1, names.Count(name => name is "EOI")) : int.MaxValue),
            OfficeProvenanceAssetFormat.Png => ReadPng(data, boxes),
            OfficeProvenanceAssetFormat.Gif => ReadGif(data, boxes, storeOffset),
            OfficeProvenanceAssetFormat.Webp => ReadRiff(data, boxes),
            _ => -1
        };
        if (end < 0) return null;
        if (allowTrailing) boxes.Add(new C2paAssetBox("c2pa.after", end, data.Length));
        else if (end != data.Length) boxes.Add(new C2paAssetBox(string.Empty, end, data.Length)); // Never matches a signed name.
        return boxes;
    }

    private static void Add(List<C2paAssetBox> boxes, string name, int offset, int end) {
        if (boxes.Count >= MaximumBoxes) throw new C2paLimitException("The file contains too many parts.");
        boxes.Add(new C2paAssetBox(name, offset, end));
    }

    /// <summary>Reads all pictures that directly follow each other, or only as many as the binding lists before the rest of the file.</summary>
    private static int ReadJpeg(byte[] data, List<C2paAssetBox> boxes, int storeOffset, int storeLength, int pictures) {
        int offset = 0;
        while (offset < data.Length) {
            if (offset == storeOffset && storeLength > 0) {
                offset += storeLength;
                Add(boxes, "C2PA", storeOffset, offset);
                continue;
            }
            if (!OfficeProvenanceJpeg.TryReadMarker(data, offset, out byte marker, out _, out _, out int end)) return -1;
            if (offset == 0 && marker != 0xD8) return -1;
            string? name = JpegName(marker);
            if (name == null) return -1;
            if (marker == 0xDA || marker is >= 0xD0 and <= 0xD7) end = EndOfScan(data, end);
            Add(boxes, name, offset, end);
            offset = end;
            if (marker == 0xD9 && (--pictures == 0 || offset + 1 >= data.Length || data[offset] != 0xFF || data[offset + 1] != 0xD8)) return offset;
        }
        return -1;
    }

    /// <summary>Entropy-coded data runs to the next marker; stuffed zero bytes and fill bytes are part of it.</summary>
    private static int EndOfScan(byte[] data, int offset) {
        for (; offset + 1 < data.Length; offset++) if (data[offset] == 0xFF && data[offset + 1] is not (0x00 or 0xFF)) return offset;
        return data.Length;
    }

    private static string? JpegName(byte marker) => marker switch {
        0x01 => "TEM",
        0xC4 => "DHT",
        0xC8 => "JPG",
        0xCC => "DAC",
        >= 0xC0 and <= 0xCF => "SOF" + (marker - 0xC0),
        >= 0xD0 and <= 0xD7 => "RST" + (marker - 0xD0),
        0xD8 => "SOI",
        0xD9 => "EOI",
        0xDA => "SOS",
        0xDB => "DQT",
        0xDC => "DNL",
        0xDD => "DRI",
        0xDE => "DHP",
        0xDF => "EXP",
        >= 0xE0 and <= 0xEF => "APP" + (marker - 0xE0),
        >= 0xF0 and <= 0xFD => "JPG" + (marker - 0xF0),
        0xFE => "COM",
        _ => null
    };

    private static int ReadPng(byte[] data, List<C2paAssetBox> boxes) {
        Add(boxes, "PNGh", 0, 8);
        int offset = 8;
        while (data.Length - offset >= 12) {
            uint length = OfficeProvenanceBinary.ReadUInt32(data, offset, littleEndian: false);
            if (length > data.Length - offset - 12) return -1;
            string name = Encoding.ASCII.GetString(data, offset + 4, 4);
            int end = offset + 12 + (int)length;
            Add(boxes, name == "caBX" ? "C2PA" : name, offset, end);
            offset = end;
            if (name == "IEND") return offset;
        }
        return -1;
    }

    private static int ReadRiff(byte[] data, List<C2paAssetBox> boxes) {
        if (data.Length < 12) return -1;
        long end = 8L + OfficeProvenanceBinary.ReadUInt32(data, 4, littleEndian: true);
        if (end > data.Length) return -1;
        Add(boxes, Encoding.ASCII.GetString(data, 8, 4), 0, 12);
        int offset = 12;
        while (offset < end) {
            if (end - offset < 8) return -1;
            uint length = OfficeProvenanceBinary.ReadUInt32(data, offset + 4, littleEndian: true);
            long next = offset + 8L + length + (length & 1);
            if (next > end) return -1;
            string name = Encoding.ASCII.GetString(data, offset, 4);
            if (name == "LIST" && length >= 4) name = Encoding.ASCII.GetString(data, offset + 8, 4);
            Add(boxes, name, offset, (int)next);
            offset = (int)next;
        }
        return offset;
    }

    private static int ReadGif(byte[] data, List<C2paAssetBox> boxes, int storeOffset) {
        if (data.Length < 13) return -1;
        Add(boxes, "GIF89a", 0, 6);
        int offset = 13 + ColorTable(data[10]);
        if (offset > data.Length) return -1;
        Add(boxes, "LSD", 6, offset);
        while (offset < data.Length) {
            int start = offset;
            switch (data[offset]) {
                case 0x3B:
                    Add(boxes, "3B", start, start + 1);
                    return start + 1;
                case 0x2C:
                    if (data.Length - offset < 11) return -1;
                    offset += 10 + ColorTable(data[offset + 9]);
                    Add(boxes, "2C", start, offset);
                    int image = offset;
                    offset = SkipSubBlocks(data, offset + 1); // LZW minimum code size, then the data.
                    if (offset < 0) return -1;
                    Add(boxes, "TBID", image, offset);
                    break;
                case 0x21:
                    if (data.Length - offset < 3) return -1;
                    byte label = data[offset + 1];
                    offset = SkipSubBlocks(data, offset + 2);
                    if (offset < 0) return -1;
                    Add(boxes, start == storeOffset ? "C2PA" : "21" + label.ToString("X2", System.Globalization.CultureInfo.InvariantCulture), start, offset);
                    break;
                default: return -1;
            }
        }
        return -1;
    }

    private static int ColorTable(byte packed) => (packed & 0x80) == 0 ? 0 : 3 << ((packed & 0x07) + 1);

    private static int SkipSubBlocks(byte[] data, int offset) {
        while (offset < data.Length) {
            int length = data[offset++];
            if (length == 0) return offset;
            offset += length;
        }
        return -1;
    }
}

/// <summary>One file in a ZIP package: its local header and everything up to the next header or the directory.</summary>
internal readonly record struct C2paZipEntry(string Name, int Offset, int Length, bool IsStore, bool IsEmpty) {
    /// <summary>Folder entries carry no content; the hash of the central directory still covers them.</summary>
    internal bool IsFolder => IsEmpty && Name.Length > 0 && Name[Name.Length - 1] == '/';
}

/// <summary>A strictly laid out ZIP package: entries back to back, then the central directory, then the end record. No ZIP64.</summary>
internal sealed class C2paZipPackage {
    internal const string StoreName = "META-INF/content_credential.c2pa";
    private const int MaximumEntries = 65_535;

    private C2paZipPackage(List<C2paZipEntry> entries, int directoryOffset, int storeCrcOffset, int commentLength) {
        Entries = entries;
        DirectoryOffset = directoryOffset;
        StoreCrcOffset = storeCrcOffset;
        CommentLength = commentLength;
    }

    internal List<C2paZipEntry> Entries { get; }
    internal int DirectoryOffset { get; }
    /// <summary>Position of the credential's checksum, which the directory hash leaves out.</summary>
    internal int StoreCrcOffset { get; }
    internal int CommentLength { get; }

    /// <summary>Reads a package. Null when its layout is not supported, or when it has no credential although one is needed.</summary>
    internal static C2paZipPackage? TryRead(byte[] data, bool requireStore = true) {
        // Readers search from the end, so the last end record has to be the real one. An earlier one that also fits the file
        // could be read in its place; one that does not, for example in an embedded ZIP file, is content.
        int end = -1;
        for (int offset = data.Length - 22; offset >= 0 && offset >= data.Length - 22 - ushort.MaxValue; offset--) {
            if (OfficeProvenanceBinary.ReadUInt32(data, offset, true) != 0x06054B50) continue;
            bool fits = offset + 22 + OfficeProvenanceBinary.ReadUInt16(data, offset + 20, true) == data.Length;
            if (end < 0 ? !fits : fits) return null;
            if (end < 0) end = offset;
        }
        if (end < 0 || OfficeProvenanceBinary.ReadUInt32(data, end + 4, true) != 0) return null; // One disk only.
        int count = OfficeProvenanceBinary.ReadUInt16(data, end + 10, true);
        uint size = OfficeProvenanceBinary.ReadUInt32(data, end + 12, true), start = OfficeProvenanceBinary.ReadUInt32(data, end + 16, true);
        if (count == MaximumEntries || (long)start + size != end) return null;

        var headers = new List<(string Name, int Local, uint Compressed, int CrcOffset, int Method)>();
        int cursor = (int)start;
        for (int index = 0; index < count; index++) {
            if (end - cursor < 46 || OfficeProvenanceBinary.ReadUInt32(data, cursor, true) != 0x02014B50) return null;
            int nameLength = OfficeProvenanceBinary.ReadUInt16(data, cursor + 28, true);
            int total = 46 + nameLength + OfficeProvenanceBinary.ReadUInt16(data, cursor + 30, true) + OfficeProvenanceBinary.ReadUInt16(data, cursor + 32, true);
            uint compressed = OfficeProvenanceBinary.ReadUInt32(data, cursor + 20, true), local = OfficeProvenanceBinary.ReadUInt32(data, cursor + 42, true);
            if (total > end - cursor || local >= start || compressed == uint.MaxValue) return null;
            string name;
            try {
                name = OfficeProvenanceBinary.DecodeUtf8(data, cursor + 46, nameLength);
            } catch (DecoderFallbackException) {
                return null;
            }
            headers.Add((name, (int)local, compressed, cursor + 16, OfficeProvenanceBinary.ReadUInt16(data, cursor + 10, true)));
            cursor += total;
        }
        if (cursor != end) return null;

        var entries = new List<C2paZipEntry>();
        var names = new HashSet<string>(StringComparer.Ordinal);
        int expected = 0, crcOffset = -1;
        List<(string Name, int Local, uint Compressed, int CrcOffset, int Method)> ordered = headers.OrderBy(header => header.Local).ToList();
        for (int index = 0; index < ordered.Count; index++) {
            (string name, int local, uint compressed, int crc, int method) = ordered[index];
            int next = index + 1 < ordered.Count ? ordered[index + 1].Local : (int)start;
            if (local != expected || next - local < 30 || OfficeProvenanceBinary.ReadUInt32(data, local, true) != 0x04034B50 || !names.Add(name)) return null;
            int nameLength = OfficeProvenanceBinary.ReadUInt16(data, local + 26, true);
            long content = local + 30L + nameLength + OfficeProvenanceBinary.ReadUInt16(data, local + 28, true);
            long trailing = next - (content + compressed);
            // Only a data descriptor (12 or 16 bytes, announced by its flag) may stand between two entries.
            bool descriptor = (OfficeProvenanceBinary.ReadUInt16(data, local + 6, true) & 0x0008) != 0;
            if (trailing < 0 || (descriptor ? trailing is not (12 or 16) : trailing != 0) || content > next ||
                nameLength != Encoding.UTF8.GetByteCount(name) || OfficeProvenanceBinary.DecodeUtf8(data, local + 30, nameLength) != name) return null;
            bool isStore = name == StoreName;
            if (isStore) {
                // Compressed or encrypted credentials are not allowed, and nothing may hide next to one.
                if (method != 0 || OfficeProvenanceBinary.ReadUInt16(data, local + 8, true) != 0 || trailing != 0) return null;
                // The local header is not signed. Its flags must be zero, and its checksum and sizes those of the signed directory.
                if (OfficeProvenanceBinary.ReadUInt16(data, local + 6, true) != 0 || OfficeProvenanceBinary.ReadUInt16(data, local + 28, true) != 0) return null;
                for (int part = 0; part < 12; part++) if (data[local + 14 + part] != data[crc + part]) return null;
                crcOffset = crc;
            }
            entries.Add(new C2paZipEntry(name, local, next - local, isStore, compressed == 0));
            expected = next;
        }
        return crcOffset < 0 && requireStore || expected != start ? null : new C2paZipPackage(entries, (int)start, crcOffset, data.Length - end - 22);
    }
}
