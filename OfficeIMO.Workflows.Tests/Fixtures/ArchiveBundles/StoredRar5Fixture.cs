using System.Text;

namespace OfficeIMO.Workflows.Tests;

/// <summary>Builds a small RAR5 envelope for synthetic stored data, using the published header and CRC fields.</summary>
internal static class StoredRar5Fixture {
    internal static byte[] Create(params (string Name, byte[] Payload)[] files) {
        using var stream = new MemoryStream();
        using var archive = new BinaryWriter(stream);
        archive.Write(new byte[] { 0x52, 0x61, 0x72, 0x21, 0x1a, 0x07, 0x01, 0x00 });
        WriteHeader(archive, [1, 0, 0]); // Main header without volume flags.
        foreach (var (name, payload) in files) {
            using var header = new MemoryStream();
            using var body = new BinaryWriter(header);
            byte[] nameBytes = Encoding.UTF8.GetBytes(name);
            body.Write((byte)2); // File header.
            body.Write((byte)2); // Header has a data area.
            body.Write7BitEncodedInt(payload.Length);
            body.Write((byte)4); // File header carries CRC-32.
            body.Write7BitEncodedInt(payload.Length);
            body.Write((byte)0x20); // Windows archive attribute.
            body.Write(Crc(payload));
            body.Write((byte)0); // Store.
            body.Write((byte)0); // Windows host.
            body.Write7BitEncodedInt(nameBytes.Length);
            body.Write(nameBytes);
            WriteHeader(archive, header.ToArray());
            archive.Write(payload);
        }
        WriteHeader(archive, [5, 0, 0]); // End header without continuation.
        return stream.ToArray();
    }

    private static void WriteHeader(BinaryWriter archive, byte[] body) {
        using var stream = new MemoryStream();
        using var header = new BinaryWriter(stream);
        header.Write7BitEncodedInt(body.Length);
        header.Write(body);
        byte[] checkedBytes = stream.ToArray();
        archive.Write(Crc(checkedBytes));
        archive.Write(checkedBytes);
    }

    internal static uint Crc(ReadOnlySpan<byte> bytes) {
        uint crc = uint.MaxValue;
        foreach (byte value in bytes) {
            crc ^= value;
            for (int bit = 0; bit < 8; bit++) crc = (crc >> 1) ^ ((crc & 1) == 1 ? 0xedb88320U : 0);
        }
        return ~crc;
    }
}
