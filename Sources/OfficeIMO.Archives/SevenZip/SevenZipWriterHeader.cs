using OfficeIMO.Archives.SevenZip;
using OfficeIMO.Drawing;

namespace OfficeIMO.Archives;

/// <summary>Writes the plain 7z signature, stream tables and inline member properties.</summary>
internal static class SevenZipWriterHeader {
    private static readonly byte[] Signature = { 0x37, 0x7a, 0xbc, 0xaf, 0x27, 0x1c, 0, 4 };
    internal readonly record struct Member(byte[] Name, bool IsDirectory, long Size, uint Crc, long FileTime, uint Attributes);
    /// <summary>One packed stream, holding the next <paramref name="Files"/> nonempty members in order.</summary>
    internal readonly record struct Folder(int Files, long Size, long PackedSize, Encryption? Aes);
    /// <summary>The AES coder of one folder: its properties and its unpadded output, which feeds the next coder.</summary>
    internal readonly record struct Encryption(byte[] Properties, long LogicalSize);

    internal static MemoryStream Create(IReadOnlyList<Member> members, IReadOnlyList<Folder> folders, SevenZipCompressionMethod method,
        SevenZip.LzmaArchiveEncoder? encoder, ArchiveBranchFilter filter, CancellationToken token) {
        var output = new MemoryStream();
        // An archive without entries has no header, as 7-Zip writes it; libarchive rejects an empty one.
        if (members.Count == 0) return output;
        try {
            using var writer = new BinaryWriter(output, System.Text.Encoding.UTF8, leaveOpen: true);
            writer.Write((byte)0x01); // Header
            Member[] packed = members.Where(member => member.Size != 0).ToArray();
            if (packed.Length != 0) WriteStreams(writer, packed, folders, method, encoder, filter, token);
            WriteFiles(writer, members, token);
            writer.Write((byte)0); // End
            return output;
        } catch {
            output.Dispose();
            throw;
        }
    }

    /// <summary>Writes the header-of-the-header that points at the coded plain header stored after the payloads:
    /// one packed stream at <paramref name="packedOffset"/>, one folder and the plain header's CRC. The folder is LZMA,
    /// AES, or AES followed by LZMA.</summary>
    internal static MemoryStream CreateEncoded(long packedOffset, long packedSize, long plainSize, uint plainCrc, int? dictionaryBytes,
        Encryption? aes) {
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
        writer.Write((byte)(aes.HasValue && dictionaryBytes.HasValue ? 2 : 1));
        if (aes is Encryption encryption) WriteAesCoder(writer, encryption);
        if (dictionaryBytes is int dictionary) WriteLzmaCoder(writer, dictionary);
        if (aes.HasValue && dictionaryBytes.HasValue) WriteAesBindPair(writer);
        writer.Write((byte)0x0c); // CodersUnPackSize
        WriteUnpackSize(writer, plainSize, dictionaryBytes.HasValue ? aes : null);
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

    private static void WriteStreams(BinaryWriter writer, IReadOnlyList<Member> packed, IReadOnlyList<Folder> folders,
        SevenZipCompressionMethod method, SevenZip.LzmaArchiveEncoder? encoder, ArchiveBranchFilter filter, CancellationToken token) {
        bool filtered = filter != ArchiveBranchFilter.None;
        writer.Write((byte)0x04); // MainStreamsInfo
        writer.Write((byte)0x06); // PackInfo
        WriteNumber(writer, 0); // Packed data begins immediately after the signature header.
        WriteNumber(writer, folders.Count);
        writer.Write((byte)0x09); // Size
        foreach (Folder folder in folders) WriteNumber(writer, folder.PackedSize);
        writer.Write((byte)0); // End PackInfo

        writer.Write((byte)0x07); // UnPackInfo
        writer.Write((byte)0x0b); // Folder
        WriteNumber(writer, folders.Count);
        writer.Write((byte)0); // Inline folder descriptors
        foreach (Folder folder in folders) {
            token.ThrowIfCancellationRequested();
            Encryption? aes = folder.Aes;
            writer.Write((byte)((aes.HasValue ? 2 : 1) + (filtered ? 1 : 0)));
            if (aes is Encryption encryption) WriteAesCoder(writer, encryption);
            if (method == SevenZipCompressionMethod.Lzma2) {
                writer.Write((byte)0x21); // One-byte method ID and one property field.
                writer.Write((byte)0x21); // LZMA2
                WriteNumber(writer, 1);
                writer.Write(encoder!.DictionaryProperty);
            } else if (method == SevenZipCompressionMethod.Lzma) {
                WriteLzmaCoder(writer, encoder!.DictionaryBytes);
            } else {
                writer.Write((byte)1); // One-byte method ID, one input and one output.
                writer.Write((byte)0); // Copy
            }
            if (filtered) SevenZipBranchFilter.Write(writer, filter);
            if (aes.HasValue) WriteAesBindPair(writer);
            if (filtered) {
                writer.Write((byte)(aes.HasValue ? 2 : 1));
                writer.Write((byte)(aes.HasValue ? 1 : 0));
            }
        }
        writer.Write((byte)0x0c); // CodersUnPackSize
        foreach (Folder folder in folders) WriteUnpackSize(writer, folder.Size, folder.Aes, filtered);
        writer.Write((byte)0); // End UnPackInfo
        WriteSubStreams(writer, packed, folders, token);
        writer.Write((byte)0); // End MainStreamsInfo
    }

    /// <summary>Writes the member counts, sizes and digests. The format marks this block as optional, but libarchive and SharpCompress
    /// reject an archive without it, so every folder carries its member digests here, as 7-Zip writes them.</summary>
    private static void WriteSubStreams(BinaryWriter writer, IReadOnlyList<Member> packed, IReadOnlyList<Folder> folders, CancellationToken token) {
        writer.Write((byte)0x08); // SubStreamsInfo
        if (folders.Any(folder => folder.Files != 1)) {
            writer.Write((byte)0x0d); // NumUnPackStream
            foreach (Folder folder in folders) WriteNumber(writer, folder.Files);
            writer.Write((byte)0x09); // Size
            int member = 0;
            foreach (Folder folder in folders) {
                token.ThrowIfCancellationRequested();
                // The last size in a folder is what its declared total leaves.
                for (int index = 0; index < folder.Files - 1; index++) WriteNumber(writer, packed[member + index].Size);
                member += folder.Files;
            }
        }
        WriteDefinedDigests(writer);
        foreach (Member member in packed) {
            token.ThrowIfCancellationRequested();
            writer.Write(member.Crc);
        }
        writer.Write((byte)0); // End SubStreamsInfo
    }

    private static void WriteLzmaCoder(BinaryWriter writer, int dictionaryBytes) {
        writer.Write((byte)0x23); // Three-byte method ID and one property field.
        writer.Write((byte)0x03); writer.Write((byte)0x01); writer.Write((byte)0x01);
        WriteNumber(writer, 5);
        writer.Write(SevenZip.LzmaArchiveEncoder.ModelProperties);
        writer.Write((uint)dictionaryBytes);
    }

    /// <summary>Writes the 7zAES coder first, as the reference producer does; its output feeds the following coder.</summary>
    private static void WriteAesCoder(BinaryWriter writer, Encryption aes) {
        writer.Write((byte)0x24); // Four-byte method ID and one property field.
        writer.Write((byte)0x06); writer.Write((byte)0xf1); writer.Write((byte)0x07); writer.Write((byte)0x01);
        WriteNumber(writer, aes.Properties.Length);
        writer.Write(aes.Properties);
    }

    /// <summary>Binds the AES output (coder 0, output 0) to the decoder input (coder 1, input 1).</summary>
    private static void WriteAesBindPair(BinaryWriter writer) {
        WriteNumber(writer, 1);
        WriteNumber(writer, 0);
    }

    /// <summary>Writes coder output sizes in coder order: the unpadded AES output first, then the folder's decoded size.</summary>
    private static void WriteUnpackSize(BinaryWriter writer, long size, Encryption? aes, bool filtered = false) {
        if (aes is Encryption encryption) WriteNumber(writer, encryption.LogicalSize);
        if (filtered) WriteNumber(writer, size);
        WriteNumber(writer, size);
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
        foreach (Member member in members) writer.Write(member.Attributes);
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
