namespace OfficeIMO.Archives.Tests;

/// <summary>Damaged MSI compound files report the byte that holds the bad value. The expected offsets come from the
/// compound file layout: a 512-byte header, then sectors that start one sector size into the file.</summary>
public sealed class MsiCorruptionOffsetTests {
    private const int SectorSize = 512;
    private const uint EndOfChain = 0xFFFFFFFE, FatMarker = 0xFFFFFFFD;

    [Fact]
    public void UnsupportedSectorSizeReportsItsHeaderField() {
        byte[] msi = ArchiveFixtures.MsiMetadataOnly();
        msi[30] = 10;
        Assert.Equal(30, Open(msi).Offset);
    }

    [Theory]
    [InlineData(28, 0xFEFFu)] // byte order
    [InlineData(32, 7u)] // mini sector shift
    [InlineData(64, 0x00100000u)] // mini FAT sector count
    [InlineData(72, 0x00100000u)] // DIFAT sector count
    public void InvalidHeaderValueReportsItsOwnField(int field, uint value) {
        byte[] msi = ArchiveFixtures.MsiMetadataOnly();
        if (field < 40) BitConverter.GetBytes((ushort)value).CopyTo(msi, field);
        else Write32(msi, field, value);
        Assert.Equal(field, Open(msi).Offset);
    }

    [Fact]
    public void DirectoryStartOutsideTheFileReportsItsHeaderField() {
        byte[] msi = ArchiveFixtures.MsiMetadataOnly();
        Write32(msi, 48, (uint)(msi.Length / SectorSize + 5));
        Assert.Equal(48, Open(msi).Offset);
    }

    [Fact]
    public void FatSectorWithoutItsMarkerReportsItsFatEntry() {
        byte[] msi = ArchiveFixtures.MsiMetadataOnly();
        uint fatSector = Read32(msi, 76);
        Assert.Equal(FatMarker, Read32(msi, FatEntry(msi, fatSector)));
        Write32(msi, FatEntry(msi, fatSector), EndOfChain);
        Assert.Equal(FatEntry(msi, fatSector), Open(msi).Offset);
    }

    [Fact]
    public void AllocatedSectorWithoutAnOwnerReportsItsFatEntry() {
        byte[] original = ArchiveFixtures.MsiMetadataOnly();
        uint extra = (uint)(original.Length / SectorSize - 1);
        byte[] msi = original.Concat(new byte[SectorSize]).ToArray();
        Write32(msi, FatEntry(msi, extra), EndOfChain);
        Assert.Equal(FatEntry(msi, extra), Open(msi).Offset);
    }

    [Fact]
    public void StreamLargerThanTheFileReportsItsDirectorySize() {
        byte[] msi = ArchiveFixtures.MsiMetadataOnly();
        int entry = DirectoryEntries(msi).First(at => msi[at + 66] == 2);
        Write32(msi, entry + 120, (uint)msi.Length * 2);
        Assert.Equal(entry + 120, Open(msi).Offset);
    }

    [Fact]
    public void SmallStreamStartingOutsideItsMiniStreamReportsItsDirectoryStart() {
        byte[] msi = ArchiveFixtures.MsiMetadataOnly();
        int entry = DirectoryEntries(msi).First(at => msi[at + 66] == 2 && Read32(msi, at + 120) is > 0 and < 4096);
        Write32(msi, entry + 116, 0x00FFFFFF);
        Assert.Equal(entry + 116, Open(msi).Offset);
    }

    [Fact]
    public void StreamWithAChildReportsItsDirectoryEntry() {
        byte[] msi = ArchiveFixtures.MsiMetadataOnly();
        int entry = DirectoryEntries(msi).First(at => msi[at + 66] == 2);
        Write32(msi, entry + 76, 0);
        Assert.Equal(entry, Open(msi).Offset);
    }

    [Fact]
    public void VersionFourHeaderCutShortReportsWhereTheFileEnds() {
        byte[] msi = ArchiveFixtures.MsiMetadataOnly().Take(512).ToArray();
        msi[26] = 4; // a valid version 4 header, whose 4096-byte header sector the file doesn't hold
        msi[30] = 12;
        Assert.Equal(512, Open(msi).Offset);
    }

    [Fact]
    public void SecondRootReportsItsDirectoryEntry() {
        byte[] msi = ArchiveFixtures.MsiMetadataOnly();
        int entry = DirectoryEntries(msi).First(at => msi[at + 66] == 2);
        msi[entry + 66] = 5;
        Assert.Equal(entry, Open(msi).Offset);
    }

    [Fact]
    public void StreamNameWithAPathSeparatorReportsItsDirectoryEntry() {
        byte[] msi = ArchiveFixtures.MsiMetadataOnly();
        int entry = DirectoryEntries(msi).First(at => msi[at + 66] == 2);
        msi[entry] = (byte)'/';
        msi[entry + 1] = 0;
        Assert.Equal(entry, Open(msi).Offset);
    }

    private static ArchiveCorruptionException Open(byte[] msi) =>
        Assert.Throws<ArchiveCorruptionException>(() => ArchiveReader.Open(new MemoryStream(msi)).Dispose());

    /// <summary>The byte offset of the FAT entry for <paramref name="sector"/>; the fixtures need only the header's
    /// 109 FAT sector slots.</summary>
    private static int FatEntry(byte[] msi, uint sector) =>
        (int)(Read32(msi, 76 + (int)(sector / 128) * 4) + 1) * SectorSize + (int)(sector % 128) * 4;

    /// <summary>The byte offset of every 128-byte directory entry, following the directory's sector chain.</summary>
    private static IEnumerable<int> DirectoryEntries(byte[] msi) {
        for (uint sector = Read32(msi, 48); sector != EndOfChain; sector = Read32(msi, FatEntry(msi, sector))) {
            for (int entry = 0; entry < SectorSize / 128; entry++) yield return (int)(sector + 1) * SectorSize + entry * 128;
        }
    }

    private static uint Read32(byte[] bytes, int offset) => BitConverter.ToUInt32(bytes, offset);

    private static void Write32(byte[] bytes, int offset, uint value) => BitConverter.GetBytes(value).CopyTo(bytes, offset);
}
