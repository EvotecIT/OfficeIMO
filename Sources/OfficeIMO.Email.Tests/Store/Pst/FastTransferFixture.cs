using System.Text;

namespace OfficeIMO.Email.Store.Tests;

/// <summary>One serialized message with recipients, an attachment and an embedded message.</summary>
internal static class FastTransferFixture {
    internal static readonly Guid PropertySet = new("AABECB44-0283-4AD4-AE07-3A4B359A18E9");

    internal static byte[] CreateMessage() {
        // MS-OXCFXICS 2.2.4.1 and 2.2.4.2. The fixture writes wire tags and little-endian lengths
        // independently of the parser and the PST writer.
        using var buffer = new MemoryStream();
        using var wire = new BinaryWriter(buffer, Encoding.UTF8, leaveOpen: true);
        wire.Write(0x400C0003u);
        WriteUnicode(wire, 0x001A001F, "IPM.Note");
        WriteUnicode(wire, 0x0037001F, "Raport Łódź");
        wire.Write(0x3FFD0003u);
        wire.Write(1252);
        wire.Write(0x3FDE0003u);
        wire.Write(65001);
        wire.Write(0x10130102u);
        WriteBytes(wire, Encoding.UTF8.GetBytes("<p>Ł</p>"));
        wire.Write(0x0E070003u);
        wire.Write(0);
        wire.Write(0x12340003u);
        wire.Write(1);
        wire.Write(0x8ACE101Fu);
        wire.Write(PropertySet.ToByteArray());
        wire.Write((byte)1);
        wire.Write(Encoding.Unicode.GetBytes("Labels\0"));
        wire.Write(2);
        WriteBytes(wire, Encoding.Unicode.GetBytes("red\0"));
        WriteBytes(wire, Encoding.Unicode.GetBytes("bleu\0"));

        wire.Write(0x40160003u);
        wire.Write(0x0E12000Du);
        wire.Write(0x40030003u);
        wire.Write(0x0C150003u);
        wire.Write(1);
        WriteUnicode(wire, 0x3003001F, "ok@example.test");
        wire.Write(0x3001001Eu);
        WriteBytes(wire, new byte[] { 0xA3, 0 }); // Ł in the 1250 transfer connection code page.
        wire.Write(0x8ACF000Bu);
        wire.Write(PropertySet.ToByteArray());
        wire.Write((byte)0);
        wire.Write(0x8034u);
        wire.Write((ushort)1);
        wire.Write(0x40040003u);

        wire.Write(0x40160003u);
        wire.Write(0x0E13000Du);
        wire.Write(0x40000003u);
        wire.Write(0x0E210003u);
        wire.Write(0);
        wire.Write(0x37050003u);
        wire.Write(1);
        WriteUnicode(wire, 0x3707001F, "notes.bin");
        WriteUnicode(wire, 0x3712001F, "<notes@fixture>");
        wire.Write(0x37140003u);
        wire.Write(4);
        wire.Write(0x7FFF000Bu);
        wire.Write((ushort)1);
        wire.Write(0x12340003u);
        wire.Write(2);
        wire.Write(0x37010102u);
        WriteBytes(wire, new byte[] { 0xFF, 0x03, 0x00, 0x0C, 0x40 });
        wire.Write(0x400E0003u);

        wire.Write(0x40000003u);
        wire.Write(0x0E210003u);
        wire.Write(1);
        wire.Write(0x37050003u);
        wire.Write(5);
        wire.Write(0x40010003u);
        WriteUnicode(wire, 0x001A001F, "IPM.Note");
        WriteUnicode(wire, 0x0037001F, "Nested");
        wire.Write(0x12340003u);
        wire.Write(3);
        wire.Write(0x40020003u);
        wire.Write(0x400E0003u);
        wire.Write(0x400D0003u);
        return buffer.ToArray();
    }

    private static void WriteUnicode(BinaryWriter writer, uint tag, string value) {
        writer.Write(tag);
        WriteBytes(writer, Encoding.Unicode.GetBytes(value + "\0"));
    }

    private static void WriteBytes(BinaryWriter writer, byte[] bytes) {
        writer.Write(bytes.Length);
        writer.Write(bytes);
    }
}
