using System.Buffers.Binary;

namespace OfficeIMO.Archives.Tests;

public sealed partial class ZipVolumePrefixTests {
    [Theory]
    [InlineData(0)]
    [InlineData(17)]
    [InlineData(56)]
    public void ReadsZip64TailWithDirectoryOnPreviousDisk(int bytesOnFinalDisk) {
        byte[][] parts = FiveTrueParts("native-stream", "stream").Take(4).Select(File.ReadAllBytes)
            .Concat(new[] { File.ReadAllBytes(Fixture("zip64-split", "tail-masked.zip")) }).ToArray();
        byte[] tail = parts[4];
        int locator = tail.Length - 42;
        BinaryPrimitives.WriteUInt32LittleEndian(tail.AsSpan(locator + 16), 6);
        int cut = locator - bytesOnFinalDisk;
        if (bytesOnFinalDisk == 56) {
            // The directory stays on disk 4, while the entire ending moves to disk 5.
            BinaryPrimitives.WriteUInt32LittleEndian(tail.AsSpan(cut + 16), 5);
            BinaryPrimitives.WriteUInt64LittleEndian(tail.AsSpan(cut + 24), 0);
            BinaryPrimitives.WriteUInt32LittleEndian(tail.AsSpan(locator + 4), 5);
            BinaryPrimitives.WriteUInt64LittleEndian(tail.AsSpan(locator + 8), 0);
        } else {
            // Each end record counts central entries on the disk where that record begins.
            BinaryPrimitives.WriteUInt16LittleEndian(tail.AsSpan(locator + 24), 5);
            BinaryPrimitives.WriteUInt16LittleEndian(tail.AsSpan(locator + 28), 0);
        }
        parts[4] = tail.Take(cut).ToArray();
        byte[] last = tail.Skip(cut).ToArray();
        byte[][] split = parts.Concat(new[] { last }).ToArray();
        VerifySplitMember(split);
        last[bytesOnFinalDisk + 4] ^= 1;
        Assert.Throws<ArchiveCorruptionException>(() => VerifySplitMember(split));
    }

    [Theory]
    [InlineData("signed", true)]
    [InlineData("unsigned", false)]
    public void ReadsWideDescriptorAcrossDisksWithOnlyOneCentralSizeReplacement(string signature, bool replaceExpanded) {
        string[] paths = FiveTrueParts("zip64-split", "descriptor-64");
        string stem = "descriptor-64-" + signature;
        paths[3] = Fixture("zip64-split", stem + ".z04");
        paths[4] = Fixture("zip64-split", stem + ".zip");
        byte[][] parts = paths.Select(File.ReadAllBytes).ToArray();
        byte[] tail = parts[4];
        int central = tail.Length - 22 - 75;
        int extra = central + 46 + "large.bin".Length;
        int removed = extra + 4 + (replaceExpanded ? 8 : 0);
        Array.Copy(tail, removed, tail, central + (replaceExpanded ? 20 : 24), 4);
        tail[central + 30] = 12;
        tail[extra + 2] = 8;
        tail[tail.Length - 22 + 12] = 67;
        parts[4] = tail.Take(removed).Concat(tail.Skip(removed + 8)).ToArray();
        VerifySplitMember(parts);
        parts[4][central - 1] ^= 1;
        Assert.Throws<ArchiveCorruptionException>(() => VerifySplitMember(parts));

        parts[4][central - 1] ^= 1;
        // A contradictory ZIP64 size pair must not hide behind zero classic fields.
        Array.Clear(parts[0], 4 + 18, 8);
        parts[0][4 + 30 + "large.bin".Length + 4] = 1;
        Assert.Throws<ArchiveCorruptionException>(() => VerifySplitMember(parts));
    }

    private static void VerifySplitMember(byte[][] parts) {
        var streams = parts.Select(part => new MemoryStream(part, writable: false)).ToArray();
        try {
            using var archive = ArchiveReader.Open(streams);
            using var decoded = archive.OpenRead(Assert.Single(archive.Entries).Ordinal);
            AssertPayload(decoded, 327680, LargeSha256);
        } finally {
            foreach (var stream in streams) stream.Dispose();
        }
    }

    [ArchiveLargeMemberTests.LargeArchiveFact]
    public void ReadsPrefixedZip64MemberBeyondFourGiB() {
        ReadLargeMember(relative: false);
        ReadLargeMember(relative: true);
    }

    private static void ReadLargeMember(bool relative) {
        const long size = 1L << 32;
        using var file = new FileStream(Path.GetTempFileName(), FileMode.Create, FileAccess.ReadWrite,
            FileShare.None, 4096, FileOptions.DeleteOnClose);
        using var writer = new BinaryWriter(file);
        writer.Write(new byte[PrefixBytes]);
        long origin = relative ? PrefixBytes : 0;
        long first = file.Position - origin;
        // Stored member containing exactly 2^32 zero bytes, CRC-32 0xd202ef8d.
        writer.Write(0x04034b50);
        void WriteStoredFields() {
            writer.Write((ushort)45);
            writer.Write(new byte[8]);
            writer.Write(0xd202ef8dU);
            writer.Write(ulong.MaxValue);
            writer.Write((ushort)1);
            writer.Write((ushort)20);
        }
        WriteStoredFields();
        writer.Write((byte)'a');
        writer.Write(0x00100001);
        writer.Write(size);
        writer.Write(size);
        file.Position += size;

        // Preserve the last 7-Zip member, including its Deflate stream and timestamp extra.
        byte[] bytes = ByteParts().SelectMany(File.ReadAllBytes).ToArray();
        int eocd = bytes.Length - 22;
        int directory = BinaryPrimitives.ReadInt32LittleEndian(bytes.AsSpan(eocd + 16));
        int central = eocd - 46 - "late.bin".Length - 36;
        int local = BinaryPrimitives.ReadInt32LittleEndian(bytes.AsSpan(central + 42));
        long second = file.Position - origin;
        BinaryPrimitives.WriteUInt16LittleEndian(bytes.AsSpan(local + 4), 45);
        writer.Write(bytes, local, directory - local);
        long start = file.Position - origin;
        writer.Write(0x02014b50);
        writer.Write((ushort)45);
        WriteStoredFields();
        writer.Write(new byte[10]);
        writer.Write((uint)first);
        writer.Write((byte)'a');
        writer.Write(0x00100001);
        writer.Write(size);
        writer.Write(size);
        BinaryPrimitives.WriteUInt16LittleEndian(bytes.AsSpan(central + 6), 45);
        BinaryPrimitives.WriteUInt16LittleEndian(bytes.AsSpan(central + 30), 48);
        BinaryPrimitives.WriteUInt32LittleEndian(bytes.AsSpan(central + 42), uint.MaxValue);
        writer.Write(bytes, central, eocd - central);
        writer.Write(0x00080001);
        writer.Write(second);
        long end = file.Position - origin;
        writer.Write(0x06064b50);
        writer.Write(44L);
        writer.Write(0x002d002d);
        writer.Write(0L);
        writer.Write(2L);
        writer.Write(2L);
        writer.Write(end - start);
        writer.Write(start);
        writer.Write(0x07064b50);
        writer.Write(0);
        writer.Write(end);
        writer.Write(1);
        writer.Write(0x06054b50);
        writer.Write(0);
        writer.Write(0x00020002);
        writer.Write((uint)(end - start));
        writer.Write(uint.MaxValue);
        writer.Write((ushort)0);

        using var archive = ArchiveReader.Open(file, new ArchiveReaderOptions {
            MaxZipPrefixBytes = PrefixBytes, MaxInputBytes = file.Length, MaxTemporaryBytes = file.Length,
            MaxEntryBytes = size, MaxExpandedBytes = file.Length + 8192
        });
        using var decoded = archive.OpenRead(Assert.Single(archive.Entries, x => x.RawName == "late.bin").Ordinal);
        AssertPayload(decoded, 6642, LateSha256);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void DistinguishesStoredCrcFromOptionalSignatureAcrossDiskBoundary(bool signed) {
        const uint signature = 0x08074b50;
        byte[] payload = { 0xac, 0x0a, 0x7a, 0xd5 }; // CRC-32 equals the optional signature.
        using var buffer = new MemoryStream();
        using var writer = new BinaryWriter(buffer);
        writer.Write(signature); // Spanning marker
        writer.Write(0x04034b50);
        writer.Write((ushort)20);
        writer.Write((ushort)8);
        writer.Write(new byte[18]);
        writer.Write((ushort)1);
        writer.Write((ushort)0);
        writer.Write((byte)'a');
        writer.Write(payload);
        if (signed) writer.Write(signature);
        int cut = (int)buffer.Position + 2;
        writer.Write(signature);
        writer.Write(payload.Length);
        writer.Write(payload.Length);
        int directory = (int)buffer.Position;
        writer.Write(0x02014b50);
        writer.Write((ushort)20);
        writer.Write((ushort)20);
        writer.Write((ushort)8);
        writer.Write(new byte[6]);
        writer.Write(signature);
        writer.Write(payload.Length);
        writer.Write(payload.Length);
        writer.Write((ushort)1);
        writer.Write(new byte[12]);
        writer.Write(4);
        writer.Write((byte)'a');
        writer.Write(0x06054b50);
        for (int field = 0; field < 4; field++) writer.Write((ushort)1);
        writer.Write(47);
        writer.Write(directory - cut);
        writer.Write((ushort)0);

        byte[] zip = buffer.ToArray();
        using var first = new MemoryStream(zip, 0, cut, writable: false);
        using var last = new MemoryStream(zip, cut, zip.Length - cut, writable: false);
        using var archive = ArchiveReader.Open(new Stream[] { first, last });
        using var decoded = archive.OpenRead(0);
        using var result = new MemoryStream();
        decoded.CopyTo(result);
        Assert.Equal(payload, result.ToArray());
    }
}
