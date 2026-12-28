using OfficeIMO.Drawing;

namespace OfficeIMO.Archives.Tests;

public sealed class ArchiveZipUnicodePathTests {
    // Shift-JIS bytes for 日本.txt, as 7-Zip and WinRAR on Japanese Windows write them without the UTF-8 flag.
    private static readonly byte[] ShiftJisName = { 0x93, 0xfa, 0x96, 0x7b, (byte)'.', (byte)'t', (byte)'x', (byte)'t' };
    private static readonly byte[] Payload = Encoding.ASCII.GetBytes("content");

    [Fact]
    public void UnflaggedLegacyNamesUseAMatchingUnicodePathField() {
        byte[] zip = StoredZip(ShiftJisName, UnicodePath(ShiftJisName, "日本.txt"));

        using var inspection = ArchiveReader.Open(new MemoryStream(zip));
        Assert.Equal("日本.txt", Assert.Single(inspection.Entries).RawName);
        Assert.Equal(Payload, Assert.Single(inspection.ReadFiles()).Bytes.ToArray());
        Assert.Equal("日本.txt", Assert.Single(ArchiveFormatReader.ReadZip(zip)).RelativePath);
    }

    [Fact]
    public void UnicodePathFieldReplacesAnAsciiFallbackName() {
        // Archivers write an ASCII transliteration as the legacy name when the code page cannot hold the real one.
        byte[] fallback = Encoding.ASCII.GetBytes("cafe.txt");
        byte[] zip = StoredZip(fallback, UnicodePath(fallback, "café.txt"));

        using var inspection = ArchiveReader.Open(new MemoryStream(zip));

        Assert.Equal("café.txt", Assert.Single(inspection.Entries).RawName);
        Assert.Equal("café.txt", Assert.Single(ArchiveFormatReader.ReadZip(zip)).RelativePath);
    }

    [Fact]
    public void UnicodePathFieldWinsOverAnExplicitLegacyCodePage() {
        byte[] zip = StoredZip(ShiftJisName, UnicodePath(ShiftJisName, "日本.txt"));

        using var inspection = ArchiveReader.Open(new MemoryStream(zip), new() { ZipLegacyCodePage = 1250 });

        Assert.Equal("日本.txt", Assert.Single(inspection.Entries).RawName);
    }

    [Fact]
    public void DoubleByteLegacyCodePageDecodesWithoutTheHostRegisteringAProvider() {
        // No Unicode Path field, so the name decodes through ZipLegacyCodePage. The test host never calls
        // Encoding.RegisterProvider; on net472 and netstandard2.0 builds this needs the code-page package.
        byte[] zip = StoredZip(ShiftJisName, Array.Empty<byte>());

        using var inspection = ArchiveReader.Open(new MemoryStream(zip), new() { ZipLegacyCodePage = 932 });

        Assert.Equal("日本.txt", Assert.Single(inspection.Entries).RawName);
    }

    [Fact]
    public void StaleUnicodePathFieldIsIgnored() {
        // A field whose CRC-32 belongs to another name was written before the entry was renamed.
        byte[] otherName = Encoding.ASCII.GetBytes("old.txt");
        byte[] zip = StoredZip(ShiftJisName, UnicodePath(otherName, "古い.txt"));

        using var inspection = ArchiveReader.Open(new MemoryStream(zip));
        Assert.Throws<NotSupportedException>(() => inspection.OpenRead(0));
    }

    [Fact]
    public void StaleUnicodePathFieldDoesNotHideACurrentOne() {
        byte[] stale = UnicodePath(Encoding.ASCII.GetBytes("old.txt"), "古い.txt");
        byte[] zip = StoredZip(ShiftJisName, stale.Concat(UnicodePath(ShiftJisName, "日本.txt")).ToArray());

        using var inspection = ArchiveReader.Open(new MemoryStream(zip));

        Assert.Equal("日本.txt", Assert.Single(inspection.Entries).RawName);
    }

    [Fact]
    public void MalformedUnicodePathFieldDoesNotHideAValidOne() {
        byte[] malformed = UnicodePath(ShiftJisName, "x");
        malformed[malformed.Length - 1] = 0xFF;
        byte[] zip = StoredZip(ShiftJisName, malformed.Concat(UnicodePath(ShiftJisName, "日本.txt")).ToArray());

        using var inspection = ArchiveReader.Open(new MemoryStream(zip));

        Assert.Equal("日本.txt", Assert.Single(inspection.Entries).RawName);
    }

    private static byte[] UnicodePath(byte[] rawName, string name) {
        byte[] utf8 = Encoding.UTF8.GetBytes(name);
        var field = new byte[4 + 5 + utf8.Length];
        BitConverter.GetBytes((ushort)0x7075).CopyTo(field, 0);
        BitConverter.GetBytes((ushort)(5 + utf8.Length)).CopyTo(field, 2);
        field[4] = 1;
        BitConverter.GetBytes(OfficeCrc32.Compute(rawName, 0, rawName.Length)).CopyTo(field, 5);
        utf8.CopyTo(field, 9);
        return field;
    }

    [Theory]
    [InlineData(1, false)]
    [InlineData(3, false)]
    [InlineData(4, true)] // A whole field header is a field, so it has to be complete and well formed.
    public void ZipalignPaddingInTheLocalExtraFieldIsRead(int padding, bool nonzero) {
        var extra = new byte[padding];
        if (nonzero) extra[2] = 9;
        using var inspection = ArchiveReader.Open(new MemoryStream(StoredZip(Encoding.ASCII.GetBytes("res.arsc"), Array.Empty<byte>(), extra)));
        Assert.Equal(nonzero ? ArchiveVerificationStatus.Invalid : ArchiveVerificationStatus.Verified, Assert.Single(inspection.Verify().Members).Status);
    }

    internal static byte[] StoredZip(byte[] name, byte[] extra, byte[]? localExtra = null) {
        localExtra ??= extra;
        uint crc = OfficeCrc32.Compute(Payload, 0, Payload.Length);
        using var stream = new MemoryStream();
        using var writer = new BinaryWriter(stream);
        writer.Write(0x04034b50u); writer.Write((ushort)20); writer.Write((ushort)0); writer.Write((ushort)0);
        writer.Write((ushort)0); writer.Write((ushort)0x21); writer.Write(crc);
        writer.Write((uint)Payload.Length); writer.Write((uint)Payload.Length);
        writer.Write((ushort)name.Length); writer.Write((ushort)localExtra.Length); writer.Write(name); writer.Write(localExtra);
        writer.Write(Payload);
        long central = stream.Position;
        writer.Write(0x02014b50u); writer.Write((ushort)20); writer.Write((ushort)20); writer.Write((ushort)0);
        writer.Write((ushort)0); writer.Write((ushort)0); writer.Write((ushort)0x21); writer.Write(crc);
        writer.Write((uint)Payload.Length); writer.Write((uint)Payload.Length);
        writer.Write((ushort)name.Length); writer.Write((ushort)extra.Length); writer.Write((ushort)0);
        writer.Write((ushort)0); writer.Write((ushort)0); writer.Write(0u); writer.Write(0u);
        writer.Write(name); writer.Write(extra);
        long end = stream.Position;
        writer.Write(0x06054b50u); writer.Write((ushort)0); writer.Write((ushort)0); writer.Write((ushort)1);
        writer.Write((ushort)1); writer.Write((uint)(end - central)); writer.Write((uint)central); writer.Write((ushort)0);
        writer.Flush();
        return stream.ToArray();
    }
}
