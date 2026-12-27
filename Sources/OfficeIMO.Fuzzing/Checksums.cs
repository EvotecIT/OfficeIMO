using System.Buffers.Binary;
using System.Text;
using OfficeIMO.Archives.Compression;

namespace OfficeIMO.Fuzzing;

/// <summary>
/// Writes correct checksums into a mutated file. Without this nearly every change to a format with checked headers ends at the
/// checksum, and the code that reads the header never sees a damaged value. A real attacker would do the same.
/// </summary>
internal static class Checksums {
    /// <summary>The file with corrected header checksums, or the same bytes when the format has none that is known here.</summary>
    public static byte[] Repair(byte[] input) {
        byte[] data = (byte[])input.Clone();
        if (Starts(data, [0x37, 0x7A, 0xBC, 0xAF, 0x27, 0x1C])) SevenZip(data);
        else if (Starts(data, [0x52, 0x61, 0x72, 0x21, 0x1A, 0x07, 0x01, 0x00])) Rar5(data);
        else if (Starts(data, [0x52, 0x61, 0x72, 0x21, 0x1A, 0x07, 0x00])) RarLegacy(data);
        else if (Starts(data, [0xFD, 0x37, 0x7A, 0x58, 0x5A, 0x00])) Xz(data);
        else if (Starts(data, [0x04, 0x22, 0x4D, 0x18])) Lz4(data);
        else if (data.Length > 12 && data[0] == 0x20 && data[1] == 0 && data[2] == 0 && data[3] == 0) AddressBook(data);
        else if (data.Length >= 512 && data.AsSpan(257, 5).SequenceEqual("ustar"u8)) Tar(data);
        else if (data.Length > 34 * 1024 && data.AsSpan(0x8001, 4).IndexOfAny("CD00"u8) >= 0) Udf(data);
        return data;
    }

    private static bool Starts(byte[] data, ReadOnlySpan<byte> signature) => data.AsSpan().StartsWith(signature);

    private static void SevenZip(byte[] data) {
        if (data.Length < 32) return;
        ulong offset = BinaryPrimitives.ReadUInt64LittleEndian(data.AsSpan(12)), size = BinaryPrimitives.ReadUInt64LittleEndian(data.AsSpan(20));
        if (offset <= (ulong)data.Length - 32 && size <= (ulong)data.Length - 32 - offset) {
            BinaryPrimitives.WriteUInt32LittleEndian(data.AsSpan(28), Crc32.Hash(data.AsSpan(32 + (int)offset, (int)size)));
        }
        BinaryPrimitives.WriteUInt32LittleEndian(data.AsSpan(8), Crc32.Hash(data.AsSpan(12, 20)));
    }

    private static void Rar5(byte[] data) {
        long position = 8;
        while (position + 7 <= data.Length) {
            int at = (int)position + 4;
            if (!Number(data, ref at, out ulong size) || size == 0 || size > (ulong)(data.Length - at)) return;
            int end = at + (int)size;
            BinaryPrimitives.WriteUInt32LittleEndian(data.AsSpan((int)position), Crc32.Hash(data.AsSpan((int)position + 4, end - (int)position - 4)));
            if (!Number(data, ref at, out _) || !Number(data, ref at, out ulong flags)) return;
            ulong content = 0;
            if ((flags & 1) != 0 && !Number(data, ref at, out _)) return;
            if ((flags & 2) != 0 && !Number(data, ref at, out content)) return;
            if (content > (ulong)(data.Length - end)) return;
            position = end + (long)content;
        }
    }

    private static bool Number(byte[] data, ref int at, out ulong value) {
        value = 0;
        for (int shift = 0; shift < 63 && at < data.Length; shift += 7) {
            byte next = data[at++];
            value |= (ulong)(next & 0x7F) << shift;
            if (next < 0x80) return true;
        }
        return false;
    }

    private static void RarLegacy(byte[] data) {
        long position = 7;
        while (position + 7 <= data.Length) {
            Span<byte> block = data.AsSpan((int)position);
            int size = BinaryPrimitives.ReadUInt16LittleEndian(block[5..]);
            if (size < 7 || size > block.Length) return;
            BinaryPrimitives.WriteUInt16LittleEndian(block, (ushort)Crc32.Hash(block[2..size]));
            bool hasContent = (BinaryPrimitives.ReadUInt16LittleEndian(block[3..]) & 0x8000) != 0 && size >= 11;
            position += size + (hasContent ? BinaryPrimitives.ReadUInt32LittleEndian(block[7..]) : 0L);
        }
    }

    private static void Xz(byte[] data) {
        if (data.Length < 32) return;
        BinaryPrimitives.WriteUInt32LittleEndian(data.AsSpan(8), Crc32.Hash(data.AsSpan(6, 2)));
        int header = (data[12] + 1) * 4;
        if (data[12] != 0 && 12 + header <= data.Length) {
            BinaryPrimitives.WriteUInt32LittleEndian(data.AsSpan(12 + header - 4), Crc32.Hash(data.AsSpan(12, header - 4)));
        }
        Span<byte> footer = data.AsSpan(data.Length - 12);
        if (!footer[10..].SequenceEqual("YZ"u8)) return;
        long index = (BinaryPrimitives.ReadUInt32LittleEndian(footer[4..]) + 1L) * 4;
        if (index <= data.Length - 24) {
            Span<byte> bytes = data.AsSpan(data.Length - 12 - (int)index, (int)index);
            BinaryPrimitives.WriteUInt32LittleEndian(bytes[^4..], Crc32.Hash(bytes[..^4]));
        }
        BinaryPrimitives.WriteUInt32LittleEndian(footer, Crc32.Hash(footer.Slice(4, 6)));
    }

    private static void Lz4(byte[] data) {
        if (data.Length < 7) return;
        int length = 2 + ((data[4] & 8) != 0 ? 8 : 0) + ((data[4] & 1) != 0 ? 4 : 0);
        if (4 + length < data.Length) data[4 + length] = (byte)(XxHash32.Compute(data, 4, length) >> 8);
    }

    // The checksum of an address book starts like a CRC-32 but is stored without the final inversion.
    private static void AddressBook(byte[] data) => BinaryPrimitives.WriteUInt32LittleEndian(data.AsSpan(4), ~Crc32.Hash(data.AsSpan(12)));

    private static void Tar(byte[] data) {
        for (long position = 0; position + 512 <= data.Length;) {
            Span<byte> header = data.AsSpan((int)position, 512);
            if (header.IndexOfAnyExcept((byte)0) < 0) return;
            header.Slice(148, 8).Fill((byte)' ');
            int sum = 0;
            foreach (byte value in header) sum += value;
            Encoding.ASCII.GetBytes(Convert.ToString(sum, 8).PadLeft(6, '0') + "\0 ").CopyTo(header[148..]);
            long size = 0;
            foreach (byte value in header.Slice(124, 12)) {
                if (value is >= (byte)'0' and <= (byte)'7') size = size * 8 + (value - '0');
            }
            position += 512 + (size + 511) / 512 * 512;
        }
    }

    // Every UDF descriptor starts with a tag that sums its own bytes and holds a CRC of what follows.
    private static void Udf(byte[] data) {
        for (int position = 16 * 2048; position + 2048 <= data.Length; position += 2048) {
            Span<byte> sector = data.AsSpan(position, 2048);
            int tag = BinaryPrimitives.ReadUInt16LittleEndian(sector);
            if (tag is not (>= 1 and <= 9 or >= 256 and <= 266) || sector[2] is not (2 or 3) || sector[3] != 0) continue;
            int length = BinaryPrimitives.ReadUInt16LittleEndian(sector[10..]);
            if (length <= 2032) BinaryPrimitives.WriteUInt16LittleEndian(sector[8..], Crc16(sector.Slice(16, length)));
            int sum = 0;
            for (int index = 0; index < 16; index++) if (index != 4) sum += sector[index];
            sector[4] = (byte)sum;
        }
    }

    private static ushort Crc16(ReadOnlySpan<byte> data) {
        int crc = 0;
        foreach (byte value in data) {
            crc ^= value << 8;
            for (int bit = 0; bit < 8; bit++) crc = (crc & 0x8000) != 0 ? crc << 1 ^ 0x1021 : crc << 1;
        }
        return (ushort)crc;
    }
}
