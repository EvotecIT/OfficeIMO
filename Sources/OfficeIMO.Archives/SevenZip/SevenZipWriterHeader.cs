using OfficeIMO.Drawing;

namespace OfficeIMO.Archives;

/// <summary>Writes the plain 7z signature, stream tables and inline member properties.</summary>
internal static class SevenZipWriterHeader {
    private static readonly byte[] Signature = { 0x37, 0x7a, 0xbc, 0xaf, 0x27, 0x1c, 0, 4 };
    internal readonly record struct Member(byte[] Name, bool IsDirectory, long Size, long PackedSize, uint Crc, long FileTime, int ExecuteBits);
    internal readonly record struct SolidFolder(long Size, long PackedSize, uint Crc, uint PackedCrc);

    internal static MemoryStream Create(IReadOnlyList<Member> members, SevenZipCompressionMethod method,
        SevenZip.LzmaArchiveEncoder? encoder, SolidFolder? solidFolder, CancellationToken token) {
        var output = new MemoryStream();
        try {
            using var writer = new BinaryWriter(output, System.Text.Encoding.UTF8, leaveOpen: true);
            writer.Write((byte)0x01); // Header
            Member[] packed = members.Where(member => member.Size != 0).ToArray();
            if (packed.Length != 0) WriteStreams(writer, packed, method, encoder, solidFolder, token);
            if (members.Count != 0) WriteFiles(writer, members, token);
            writer.Write((byte)0); // End
            return output;
        } catch {
            output.Dispose();
            throw;
        }
    }

    /// <summary>Writes the header-of-the-header that points at an LZMA-coded plain header stored after the payloads:
    /// one packed stream at <paramref name="packedOffset"/>, one LZMA folder and the plain header's CRC.</summary>
    internal static MemoryStream CreateEncoded(long packedOffset, long packedSize, long plainSize, uint plainCrc, int dictionaryBytes) {
        var output = new MemoryStream();
        using var writer = new BinaryWriter(output, System.Text.Encoding.UTF8, leaveOpen: true);
        writer.Write((byte)0x17); // EncodedHeader
        writer.Write((byte)0x06); // PackInfo
        WriteNumber(writer, packedOffset);
        WriteNumber(writer, 1);
        writer.Write((byte)0x09); // Size
        WriteNumber(writer, packedSize);
        writer.Write((byte)0); // End PackInfo
        writer.Write((byte)0x07); // UnPackInfo
        writer.Write((byte)0x0b); // Folder
        WriteNumber(writer, 1);
        writer.Write((byte)0); // Inline folder descriptors
        writer.Write((byte)1); // One coder
        writer.Write((byte)0x23); // Three-byte method ID and one property field.
        writer.Write((byte)0x03); writer.Write((byte)0x01); writer.Write((byte)0x01);
        WriteNumber(writer, 5);
        writer.Write(SevenZip.LzmaArchiveEncoder.ModelProperties);
        writer.Write((uint)dictionaryBytes);
        writer.Write((byte)0x0c); // CodersUnPackSize
        WriteNumber(writer, plainSize);
        WriteDefinedDigests(writer);
        writer.Write(plainCrc);
        writer.Write((byte)0); // End UnPackInfo
        writer.Write((byte)0); // End StreamsInfo
        return output;
    }

    internal static void WriteSignature(Stream destination, long packedLength, MemoryStream header) {
        using var start = new MemoryStream(20);
        using (var fields = new BinaryWriter(start, System.Text.Encoding.UTF8, leaveOpen: true)) {
            fields.Write(packedLength);
            fields.Write(header.Length);
            fields.Write(OfficeCrc32.Compute(header.GetBuffer(), 0, (int)header.Length));
        }

        using var writer = new BinaryWriter(destination, System.Text.Encoding.UTF8, leaveOpen: true);
        writer.Write(Signature);
        writer.Write(OfficeCrc32.Compute(start.GetBuffer(), 0, 20));
        writer.Write(start.GetBuffer(), 0, 20);
    }

    private static void WriteStreams(BinaryWriter writer, IReadOnlyList<Member> packed, SevenZipCompressionMethod method,
        SevenZip.LzmaArchiveEncoder? encoder, SolidFolder? solidFolder, CancellationToken token) {
        int folderCount = solidFolder.HasValue ? 1 : packed.Count;
        writer.Write((byte)0x04); // MainStreamsInfo
        writer.Write((byte)0x06); // PackInfo
        WriteNumber(writer, 0); // Packed data begins immediately after the signature header.
        WriteNumber(writer, folderCount);
        writer.Write((byte)0x09); // Size
        if (solidFolder is SolidFolder solid) {
            WriteNumber(writer, solid.PackedSize);
            WriteDefinedDigests(writer);
            writer.Write(solid.PackedCrc);
        } else {
            foreach (Member member in packed) WriteNumber(writer, member.PackedSize);
        }
        writer.Write((byte)0); // End PackInfo

        writer.Write((byte)0x07); // UnPackInfo
        writer.Write((byte)0x0b); // Folder
        WriteNumber(writer, folderCount);
        writer.Write((byte)0); // Inline folder descriptors
        for (int index = 0; index < folderCount; index++) {
            writer.Write((byte)1); // One coder
            if (method == SevenZipCompressionMethod.Lzma2) {
                writer.Write((byte)0x21); // One-byte method ID and one property field.
                writer.Write((byte)0x21); // LZMA2
                WriteNumber(writer, 1);
                writer.Write(encoder!.DictionaryProperty);
            } else if (method == SevenZipCompressionMethod.Lzma) {
                writer.Write((byte)0x23); // Three-byte method ID and one property field.
                writer.Write((byte)0x03); writer.Write((byte)0x01); writer.Write((byte)0x01);
                WriteNumber(writer, 5);
                writer.Write(SevenZip.LzmaArchiveEncoder.ModelProperties);
                writer.Write((uint)encoder!.DictionaryBytes);
            } else {
                writer.Write((byte)1); // One-byte method ID, one input and one output.
                writer.Write((byte)0); // Copy
            }
        }
        writer.Write((byte)0x0c); // CodersUnPackSize
        if (solidFolder is SolidFolder folder) {
            WriteNumber(writer, folder.Size);
            WriteDefinedDigests(writer);
            writer.Write(folder.Crc);
        } else {
            foreach (Member member in packed) WriteNumber(writer, member.Size);
            WriteDefinedDigests(writer);
            foreach (Member member in packed) writer.Write(member.Crc);
        }
        writer.Write((byte)0); // End UnPackInfo
        if (solidFolder.HasValue) WriteSolidSubStreams(writer, packed, token);
        writer.Write((byte)0); // End MainStreamsInfo
    }

    private static void WriteSolidSubStreams(BinaryWriter writer, IReadOnlyList<Member> packed, CancellationToken token) {
        writer.Write((byte)0x08); // SubStreamsInfo
        if (packed.Count > 1) {
            writer.Write((byte)0x0d); // NumUnPackStream
            WriteNumber(writer, packed.Count);
            writer.Write((byte)0x09); // Size
            for (int index = 0; index < packed.Count - 1; index++) {
                token.ThrowIfCancellationRequested();
                WriteNumber(writer, packed[index].Size);
            }
            WriteDefinedDigests(writer);
            foreach (Member member in packed) {
                token.ThrowIfCancellationRequested();
                writer.Write(member.Crc);
            }
        }
        // A single substream inherits the folder digest.
        writer.Write((byte)0); // End SubStreamsInfo
    }

    private static void WriteDefinedDigests(BinaryWriter writer) {
        writer.Write((byte)0x0a); // CRC
        writer.Write((byte)1); // All digests present
    }

    private static void WriteFiles(BinaryWriter writer, IReadOnlyList<Member> members, CancellationToken token) {
        writer.Write((byte)0x05); // FilesInfo
        WriteNumber(writer, members.Count);
        Member[] empty = members.Where(member => member.Size == 0).ToArray();
        if (empty.Length != 0) {
            WriteFlags(writer, 0x0e, members, member => member.Size == 0);
            if (empty.Any(member => !member.IsDirectory)) WriteFlags(writer, 0x0f, empty, member => !member.IsDirectory);
        }

        writer.Write((byte)0x11); // Name
        WriteNumber(writer, 1 + members.Sum(member => member.Name.LongLength + 2));
        writer.Write((byte)0); // Inline
        foreach (Member member in members) {
            token.ThrowIfCancellationRequested();
            writer.Write(member.Name);
            writer.Write((ushort)0);
        }

        writer.Write((byte)0x14); // MTime
        WriteNumber(writer, 2 + members.Count * 8L);
        WriteInlineDefined(writer);
        foreach (Member member in members) writer.Write(member.FileTime);

        writer.Write((byte)0x15); // WinAttributes
        WriteNumber(writer, 2 + members.Count * 4L);
        WriteInlineDefined(writer);
        foreach (Member member in members) {
            uint mode = (uint)(member.IsDirectory ? 0x41ed : 0x81a4 | member.ExecuteBits);
            uint attributes = member.IsDirectory ? 0x10u : 0x20u;
            writer.Write((mode << 16) | 0x8000u | attributes);
        }
        writer.Write((byte)0); // End FilesInfo
    }

    private static void WriteInlineDefined(BinaryWriter writer) {
        writer.Write((byte)1);
        writer.Write((byte)0);
    }

    private static void WriteFlags(BinaryWriter writer, byte property, IReadOnlyList<Member> members, Func<Member, bool> isSet) {
        writer.Write(property);
        WriteNumber(writer, (members.Count + 7) / 8);
        for (int start = 0; start < members.Count; start += 8) {
            byte flags = 0;
            for (int index = 0; index < 8 && start + index < members.Count; index++)
                if (isSet(members[start + index])) flags |= (byte)(0x80 >> index);
            writer.Write(flags);
        }
    }

    private static void WriteNumber(BinaryWriter writer, long value) {
        // The initial ones count the following little-endian bytes. The remaining first-byte bits hold the high bits.
        int extra = 0;
        byte prefix = 0;
        for (; extra < 8 && (ulong)value >= 1UL << (7 + 7 * extra); extra++)
            prefix |= (byte)(0x80 >> extra);
        writer.Write(extra == 8 ? byte.MaxValue : (byte)(prefix | (byte)(value >> (8 * extra))));
        for (int index = 0; index < extra; index++) writer.Write((byte)(value >> (8 * index)));
    }
}
