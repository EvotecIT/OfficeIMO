using System.IO.Compression;
using System.Text;

namespace OfficeIMO.OneNote;

internal static class OneNoteCabinetArchiveWriter {
    private const int BlockSize = 32 * 1024;
    private const ushort UtfNameAttribute = 0x0080;

    internal static byte[] Write(IReadOnlyList<OneNoteCabinetEntry> entries, long maxOutputBytes, OneNotePackageCompression compression = OneNotePackageCompression.None) {
        ArgumentNullException.ThrowIfNull(entries);
        if (entries.Count == 0 || entries.Count > ushort.MaxValue) throw new OneNoteFormatException("ONENOTE_CAB_ENTRY_COUNT", "A OneNote package must contain between 1 and 65535 entries.");
        var names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        using (var folderData = new MemoryStream())
        using (var fileTable = new MemoryStream()) {
            foreach (OneNoteCabinetEntry entry in entries) {
                string name = OneNotePackageReader.NormalizeEntryName(entry.Name);
                if (!names.Add(name)) throw new OneNoteFormatException("ONENOTE_PACKAGE_DUPLICATE_ENTRY", "The .onepkg archive contains duplicate entry paths.");
                if (entry.Data.LongLength > uint.MaxValue || folderData.Length > uint.MaxValue - entry.Data.LongLength) {
                    throw new IOException("The uncompressed OneNote package exceeds the Cabinet folder limit.");
                }
                if (Encoding.UTF8.GetByteCount(name) > 256) {
                    throw new OneNoteFormatException("ONENOTE_CAB_ENTRY_NAME", "A CAB member name exceeds 256 encoded UTF-8 bytes.");
                }
                byte[] encodedName = Encoding.UTF8.GetBytes(name.Replace('/', '\\'));
                WriteUInt32(fileTable, (uint)entry.Data.Length);
                WriteUInt32(fileTable, (uint)folderData.Length);
                WriteUInt16(fileTable, 0);
                WriteUInt16(fileTable, 0);
                WriteUInt16(fileTable, 0);
                WriteUInt16(fileTable, UtfNameAttribute);
                fileTable.Write(encodedName, 0, encodedName.Length);
                fileTable.WriteByte(0);
                folderData.Write(entry.Data, 0, entry.Data.Length);
            }

            byte[] data = folderData.ToArray();
            int blockCount = checked((int)((data.LongLength + BlockSize - 1) / BlockSize));
            if (blockCount > ushort.MaxValue) throw new IOException("The uncompressed OneNote package requires too many Cabinet data blocks.");
            bool msZip = compression == OneNotePackageCompression.MsZip;
            // Stored blocks are ranges of the folder data, so they are not copied.
            var blocks = new List<ArraySegment<byte>>(blockCount);
            long blockBytes = 0;
            for (int offset = 0; offset < data.Length; offset += BlockSize) {
                int count = Math.Min(BlockSize, data.Length - offset);
                ArraySegment<byte> block = msZip ? new ArraySegment<byte>(CompressMsZipBlock(data, offset, count)) : new ArraySegment<byte>(data, offset, count);
                blockBytes = checked(blockBytes + block.Count);
                if (blockBytes > maxOutputBytes) throw new OfficeIMO.OfficeLimitExceededException(OfficeIMO.OfficeLimitOwners.Output, "MaxOutputBytes", maxOutputBytes, blockBytes, "OneNote package output exceeds MaxOutputBytes.");
                blocks.Add(block);
            }
            const uint fileTableOffset = 44;
            long dataOffset = fileTableOffset + fileTable.Length;
            long cabinetSize = checked(dataOffset + blockBytes + blockCount * 8L);
            int outputCapacity = GetOutputCapacity(cabinetSize, maxOutputBytes);

            using (var output = new MemoryStream(outputCapacity)) {
                output.WriteByte((byte)'M'); output.WriteByte((byte)'S'); output.WriteByte((byte)'C'); output.WriteByte((byte)'F');
                WriteUInt32(output, 0);
                WriteUInt32(output, (uint)cabinetSize);
                WriteUInt32(output, 0);
                WriteUInt32(output, fileTableOffset);
                WriteUInt32(output, 0);
                output.WriteByte(3);
                output.WriteByte(1);
                WriteUInt16(output, 1);
                WriteUInt16(output, (ushort)entries.Count);
                WriteUInt16(output, 0);
                WriteUInt16(output, 0);
                WriteUInt16(output, 0);
                WriteUInt32(output, (uint)dataOffset);
                WriteUInt16(output, (ushort)blockCount);
                WriteUInt16(output, msZip ? (ushort)1 : (ushort)0);
                byte[] files = fileTable.ToArray();
                output.Write(files, 0, files.Length);
                for (int index = 0; index < blocks.Count; index++) {
                    ArraySegment<byte> block = blocks[index];
                    int expanded = Math.Min(BlockSize, data.Length - index * BlockSize);
                    // The CFDATA checksum also covers the stored and expanded sizes that follow it.
                    uint checksum = (uint)(block.Count | (expanded << 16)) ^ OneNoteCabinetChecksum.Compute(block.Array!, block.Offset, block.Count);
                    WriteUInt32(output, checksum);
                    WriteUInt16(output, (ushort)block.Count);
                    WriteUInt16(output, (ushort)expanded);
                    output.Write(block.Array!, block.Offset, block.Count);
                }
                return output.ToArray();
            }
        }
    }

    private const int MsZipMaximumBlockBytes = BlockSize + 12;

    /// <summary>Encodes one CFDATA block as an independent MSZIP frame: the "CK" signature and a final Deflate block.</summary>
    private static byte[] CompressMsZipBlock(byte[] data, int offset, int count) {
        using (var output = new MemoryStream(count / 2 + 16)) {
            output.WriteByte((byte)'C');
            output.WriteByte((byte)'K');
            using (var deflate = new DeflateStream(output, CompressionLevel.Optimal, leaveOpen: true)) deflate.Write(data, offset, count);
            if (output.Length <= MsZipMaximumBlockBytes) return output.ToArray();
        }
        // Data that does not compress is written as one final stored Deflate block so the frame stays within the MSZIP limit.
        var stored = new byte[7 + count];
        stored[0] = (byte)'C'; stored[1] = (byte)'K';
        stored[2] = 1;
        stored[3] = (byte)count; stored[4] = (byte)(count >> 8);
        stored[5] = (byte)~count; stored[6] = (byte)(~count >> 8);
        Buffer.BlockCopy(data, offset, stored, 7, count);
        return stored;
    }

    /// <summary>Validates the CAB size fields against both the caller limit and managed buffer capacity.</summary>
    internal static int GetOutputCapacity(long cabinetSize, long maxOutputBytes) {
        if (cabinetSize > uint.MaxValue || cabinetSize > maxOutputBytes) {
            throw new OfficeIMO.OfficeLimitExceededException(OfficeIMO.OfficeLimitOwners.Output, "MaxOutputBytes", maxOutputBytes, cabinetSize, "OneNote package output exceeds MaxOutputBytes.");
        }
        if (cabinetSize > int.MaxValue) {
            throw new IOException("OneNote package output exceeds the supported in-memory size.");
        }
        return checked((int)cabinetSize);
    }

    private static void WriteUInt16(Stream stream, ushort value) => FssHttpStreamObjectWriter.WriteUInt16(stream, value);
    private static void WriteUInt32(Stream stream, uint value) => FssHttpStreamObjectWriter.WriteUInt32(stream, value);
}
