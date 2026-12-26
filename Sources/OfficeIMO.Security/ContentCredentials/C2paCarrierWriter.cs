using System.Text;
using OfficeIMO.Provenance;

namespace OfficeIMO.Security;

/// <summary>Puts a manifest store into a picture that has none.</summary>
internal static class C2paCarrierWriter {
    private const int MaximumSegment = 65_535;

    internal static bool Supports(OfficeProvenanceAssetFormat format) => format is OfficeProvenanceAssetFormat.Jpeg or OfficeProvenanceAssetFormat.Png or
        OfficeProvenanceAssetFormat.Webp or OfficeProvenanceAssetFormat.Gif or OfficeProvenanceAssetFormat.Tiff or OfficeProvenanceAssetFormat.Svg;

    /// <summary>Returns the file with the store, and the range that the content binding has to leave out.</summary>
    internal static byte[] Embed(byte[] data, OfficeProvenanceAssetFormat format, byte[] store, out int offset, out int length) {
        switch (format) {
            case OfficeProvenanceAssetFormat.Jpeg:
                byte[] picture = Insert(data, FindJpegPosition(data), CreateJpegSegments(store), out int start, out int added);
                OfficeProvenanceJpeg.UpdatePictureIndex(data, picture, position => position < start ? position : position + added, int.MaxValue);
                (offset, length) = (start, added);
                return picture;
            case OfficeProvenanceAssetFormat.Png: return Insert(data, 33, CreatePngChunk(store), out offset, out length); // Behind the signature and header.
            case OfficeProvenanceAssetFormat.Webp: return EmbedWebp(data, store, out offset, out length);
            case OfficeProvenanceAssetFormat.Gif: return EmbedGif(data, store, out offset, out length);
            case OfficeProvenanceAssetFormat.Tiff: return EmbedTiff(data, store, out offset, out length);
            default: return EmbedSvg(data, store, out offset, out length);
        }
    }

    private static byte[] Insert(byte[] data, int position, byte[] carrier, out int offset, out int length) {
        if (position > data.Length) throw new InvalidDataException("The picture is cut off.");
        offset = position;
        length = carrier.Length;
        return Replace(data, position, position, carrier);
    }

    internal static byte[] Replace(byte[] data, int start, int end, byte[] content) => C2paManifestWriter.Join(
        OfficeC2paStoreLocation.Copy(data, 0, start), content, OfficeC2paStoreLocation.Copy(data, end, data.Length - end));

    /// <summary>Readers expect the JFIF and Exif segments first, so the credential follows them.</summary>
    private static int FindJpegPosition(byte[] data) {
        int offset = 2;
        while (offset + 4 <= data.Length && data[offset] == 0xFF && data[offset + 1] is 0xE0 or 0xE1) {
            int next = offset + 2 + OfficeProvenanceBinary.ReadUInt16(data, offset + 2, littleEndian: false);
            if (next > data.Length) throw new InvalidDataException("The JPEG file is cut off.");
            offset = next;
        }
        return offset;
    }

    private static byte[] CreateJpegSegments(byte[] store) {
        // Marker, length, "JP", instance and sequence number, and from the second segment on a copy of the first box header.
        const int prefix = 12, header = 8;
        using var output = new MemoryStream(store.Length + store.Length / 1000 + 64);
        var lead = new byte[prefix];
        uint sequence = 1;
        for (int offset = 0; offset < store.Length; sequence++) {
            int repeated = offset == 0 ? 0 : header;
            int count = Math.Min(store.Length - offset, MaximumSegment - (prefix - 2) - repeated);
            lead[0] = 0xFF;
            lead[1] = 0xEB;
            OfficeProvenanceBinary.WriteUInt16(lead, 2, (ushort)(prefix - 2 + repeated + count), littleEndian: false);
            lead[4] = (byte)'J';
            lead[5] = (byte)'P';
            OfficeProvenanceBinary.WriteUInt16(lead, 6, 1, littleEndian: false);
            OfficeProvenanceBinary.WriteUInt32(lead, 8, sequence, littleEndian: false);
            output.Write(lead, 0, prefix);
            output.Write(store, 0, repeated);
            output.Write(store, offset, count);
            offset += count;
        }
        return output.ToArray();
    }

    /// <summary>Takes out the segments of one credential and leaves those of other pictures in the file.</summary>
    internal static byte[] RemoveJpegSegments(byte[] data, int start, int length) {
        byte[] output = Replace(data, start, start + length, Array.Empty<byte>());
        OfficeProvenanceJpeg.UpdatePictureIndex(data, output, position => position <= start ? position : Math.Max(start, position - length), int.MaxValue);
        return output;
    }

    private static byte[] CreatePngChunk(byte[] store) {
        byte[] chunk = C2paManifestWriter.Join(new byte[4], Encoding.ASCII.GetBytes("caBX"), store, new byte[4]);
        OfficeProvenanceBinary.WriteUInt32(chunk, 0, (uint)store.Length, littleEndian: false);
        OfficeProvenanceBinary.WriteUInt32(chunk, chunk.Length - 4, OfficeIMO.Drawing.OfficeCrc32.Compute(chunk, 4, store.Length + 4), littleEndian: false);
        return chunk;
    }

    private static byte[] EmbedWebp(byte[] data, byte[] store, out int offset, out int length) {
        if (data.Length < 30 || OfficeProvenanceBinary.ReadUInt32(data, 4, littleEndian: true) != data.Length - 8) {
            throw new InvalidDataException("The WebP file is cut off or has other data behind it.");
        }
        if (!OfficeProvenanceBinary.MatchesAscii(data, 12, "VP8X")) data = Replace(data, 12, 12, CreateExtendedHeader(data));
        byte[] chunk = C2paManifestWriter.Join(Encoding.ASCII.GetBytes("C2PA"), new byte[4], store, new byte[store.Length & 1]);
        OfficeProvenanceBinary.WriteUInt32(chunk, 4, (uint)store.Length, littleEndian: true);
        byte[] output = Insert(data, data.Length, chunk, out offset, out length);
        OfficeProvenanceBinary.WriteUInt32(output, 4, (uint)output.Length - 8, littleEndian: true);
        return output;
    }

    /// <summary>Only the extended form of a WebP file can hold a credential. Its header repeats the size of the picture.</summary>
    private static byte[] CreateExtendedHeader(byte[] data) {
        int width, height;
        bool alpha = false;
        if (OfficeProvenanceBinary.MatchesAscii(data, 12, "VP8 ") && data[23] == 0x9D && data[24] == 0x01 && data[25] == 0x2A) {
            width = OfficeProvenanceBinary.ReadUInt16(data, 26, littleEndian: true) & 0x3FFF;
            height = OfficeProvenanceBinary.ReadUInt16(data, 28, littleEndian: true) & 0x3FFF;
        } else if (OfficeProvenanceBinary.MatchesAscii(data, 12, "VP8L") && data[20] == 0x2F) {
            uint bits = OfficeProvenanceBinary.ReadUInt32(data, 21, littleEndian: true);
            width = (int)(bits & 0x3FFF) + 1;
            height = (int)(bits >> 14 & 0x3FFF) + 1;
            alpha = (bits >> 28 & 1) != 0;
        } else {
            throw new InvalidDataException("The WebP file does not start with a picture.");
        }
        if (width == 0 || height == 0) throw new InvalidDataException("The WebP picture has no size.");
        var header = new byte[18];
        Encoding.ASCII.GetBytes("VP8X").CopyTo(header, 0);
        header[4] = 10;
        header[8] = (byte)(alpha ? 0x10 : 0);
        for (int index = 0; index < 3; index++) {
            header[12 + index] = (byte)(width - 1 >> (index * 8));
            header[15 + index] = (byte)(height - 1 >> (index * 8));
        }
        return header;
    }

    private static byte[] EmbedGif(byte[] data, byte[] store, out int offset, out int length) {
        if (data.Length < 13) throw new InvalidDataException("The GIF file is cut off.");
        int position = 13 + ((data[10] & 0x80) != 0 ? 3 << (data[10] & 7) + 1 : 0);
        using var output = new MemoryStream(store.Length + store.Length / 255 + 32);
        output.Write(new byte[] { 0x21, 0xFF, 11 }, 0, 3);
        output.Write(Encoding.ASCII.GetBytes("C2PA_GIF"), 0, 8);
        output.Write(new byte[] { 1, 0, 0 }, 0, 3);
        for (int start = 0; start < store.Length; start += 255) {
            int count = Math.Min(255, store.Length - start);
            output.WriteByte((byte)count);
            output.Write(store, start, count);
        }
        output.WriteByte(0);
        byte[] result = Insert(data, position, output.ToArray(), out offset, out length);
        result[4] = (byte)'9'; // The older version has no extensions.
        return result;
    }

    /// <summary>
    /// Adds the credential at the end of the file. A single directory is written again with one more entry. With several, the
    /// credential gets a directory of its own behind the last one. Nothing else moves, so all other offsets stay right.
    /// </summary>
    private static byte[] EmbedTiff(byte[] data, byte[] store, out int offset, out int length) {
        var tiff = new TiffLayout(data);
        (long directory, long count, _) = tiff.Directories[0];
        int kept = 0, before = 0;
        if (tiff.Directories.Count == 1) {
            kept = (int)count * tiff.EntrySize;
            while (before < kept && tiff.Read((int)directory + tiff.CountSize + before, 2) < OfficeProvenanceTiff.C2paTag) before += tiff.EntrySize;
        }
        int entries = (int)directory + tiff.CountSize, start = data.Length + 7 & ~7, own = start + tiff.CountSize + before;
        offset = start + tiff.CountSize + kept + tiff.EntrySize + tiff.LinkSize + 7 & ~7;
        length = store.Length;
        var output = new byte[checked(offset + length)];
        Buffer.BlockCopy(data, 0, output, 0, data.Length);
        Buffer.BlockCopy(data, entries, output, start + tiff.CountSize, before);
        Buffer.BlockCopy(data, entries + before, output, own + tiff.EntrySize, kept - before);
        tiff.Write(output, kept > 0 ? tiff.FirstLink : tiff.Directories[tiff.Directories.Count - 1].Link, start, tiff.LinkSize);
        tiff.Write(output, start, kept / tiff.EntrySize + 1, tiff.CountSize);
        tiff.Write(output, own, OfficeProvenanceTiff.C2paTag, 2);
        tiff.Write(output, own + 2, 7, 2);
        tiff.Write(output, own + 4, length, tiff.LinkSize);
        tiff.Write(output, own + 4 + tiff.LinkSize, offset, tiff.LinkSize);
        Buffer.BlockCopy(store, 0, output, offset, length);
        return output;
    }

    /// <summary>Takes out a last directory that holds nothing but a credential. Returns null when there is none.</summary>
    internal static byte[]? RemoveTiffDirectory(byte[] data) {
        var tiff = new TiffLayout(data);
        int last = tiff.Directories.Count - 1;
        (long directory, long count, _) = tiff.Directories[last];
        if (last == 0 || count != 1 || tiff.Read((int)directory + tiff.CountSize, 2) != OfficeProvenanceTiff.C2paTag) return null;
        var output = (byte[])data.Clone();
        tiff.Write(output, tiff.Directories[last - 1].Link, 0, tiff.LinkSize);
        return output;
    }

    /// <summary>The chain of directories in a TIFF or BigTIFF file.</summary>
    private sealed class TiffLayout {
        private const int MaximumDirectories = 65_536;
        private readonly byte[] _data;
        private readonly bool _little;

        internal TiffLayout(byte[] data) {
            _data = data;
            _little = data[0] == (byte)'I';
            bool big = Read(2, 2) == 43;
            EntrySize = big ? 20 : 12;
            CountSize = big ? 8 : 2;
            LinkSize = FirstLink = big ? 8 : 4;
            int link = FirstLink;
            for (long directory = Read(link, LinkSize); directory != 0; directory = Read(link, LinkSize)) {
                if (Directories.Count >= MaximumDirectories) throw new InvalidDataException("The TIFF file has too many pages.");
                if (directory < 8 || directory > data.Length - CountSize) throw new InvalidDataException("The TIFF file is damaged.");
                long count = Read((int)directory, CountSize);
                if (count is <= 0 or >= ushort.MaxValue || directory + CountSize + count * EntrySize + LinkSize > data.Length) throw new InvalidDataException("The TIFF file is damaged.");
                link = (int)directory + CountSize + (int)count * EntrySize;
                Directories.Add((directory, count, link));
            }
            if (Directories.Count == 0) throw new InvalidDataException("The TIFF file has no picture.");
        }

        internal int EntrySize { get; }
        internal int CountSize { get; }
        internal int LinkSize { get; }
        /// <summary>Position of the field that names the first directory. It is as long as its distance from the start.</summary>
        internal int FirstLink { get; }
        internal List<(long Offset, long Count, int Link)> Directories { get; } = new();

        internal long Read(int offset, int size) {
            if (offset < 0 || offset > _data.Length - size) throw new InvalidDataException("The TIFF file is cut off.");
            if (size == 2) return OfficeProvenanceBinary.ReadUInt16(_data, offset, _little);
            if (size == 4) return OfficeProvenanceBinary.ReadUInt32(_data, offset, _little);
            return OfficeProvenanceBinary.ReadUInt64(_data, offset, _little) is ulong value and <= int.MaxValue ? (long)value : throw new InvalidDataException("The TIFF file is damaged.");
        }

        internal void Write(byte[] output, int offset, long value, int size) {
            if (size == 2) OfficeProvenanceBinary.WriteUInt16(output, offset, checked((ushort)value), _little);
            else if (size == 4) OfficeProvenanceBinary.WriteUInt32(output, offset, checked((uint)value), _little);
            else OfficeProvenanceBinary.WriteUInt64(output, offset, (ulong)value, _little);
        }
    }

    private static byte[] EmbedSvg(byte[] data, byte[] store, out int offset, out int length) {
        int position = FindRootContent(data, out string prefix);
        byte[] before = Encoding.UTF8.GetBytes("<" + prefix + "metadata><c2pa:manifest xmlns:c2pa=\"http://c2pa.org/manifest\">");
        byte[] text = Encoding.ASCII.GetBytes(Convert.ToBase64String(store));
        byte[] output = Replace(data, position, position,
            C2paManifestWriter.Join(before, text, Encoding.UTF8.GetBytes("</c2pa:manifest></" + prefix + "metadata>")));
        offset = position + before.Length;
        length = text.Length;
        return output;
    }

    /// <summary>Finds the first byte behind the start tag of the root element, and the namespace prefix the element uses.</summary>
    internal static int FindRootContent(byte[] data, out string prefix) {
        if (data.Length > 1 && data[1] == 0 || data.Length > 0 && (data[0] == 0 || data[0] >= 0xFE)) {
            throw new NotSupportedException("Only files with UTF-8 text can be signed.");
        }
        int offset = 0;
        while (true) {
            offset = Array.IndexOf(data, (byte)'<', offset);
            if (offset < 0 || offset + 4 > data.Length) throw new InvalidDataException("The XML has no content.");
            string? end = data[offset + 1] == '?' ? "?>" : OfficeProvenanceBinary.MatchesAscii(data, offset, "<!--") ? "-->" : null;
            if (end == null) break;
            offset++;
            while (!OfficeProvenanceBinary.MatchesAscii(data, offset, end)) if (++offset >= data.Length) throw new InvalidDataException("The SVG file is cut off.");
        }
        if (data[offset + 1] == '!') throw new NotSupportedException("SVG files with a document type declaration cannot be signed.");
        int name = offset + 1, cursor = name;
        while (cursor < data.Length && data[cursor] > ' ' && data[cursor] is not ((byte)'>' or (byte)'/')) cursor++;
        string qualified = Encoding.UTF8.GetString(data, name, cursor - name);
        prefix = qualified.Substring(0, qualified.IndexOf(':') + 1);
        for (byte quote = 0; cursor < data.Length; cursor++) {
            byte value = data[cursor];
            if (quote != 0) {
                if (value == quote) quote = 0;
            } else if (value is (byte)'"' or (byte)'\'') {
                quote = value;
            } else if (value == '>') {
                if (data[cursor - 1] == '/') throw new NotSupportedException("The SVG file has no content.");
                return cursor + 1;
            }
        }
        throw new InvalidDataException("The SVG file is cut off.");
    }
}
