namespace OfficeIMO.OneNote.Tests;

public sealed class CabinetWriterTests {
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void WritesCabinetNamesAtThe256EncodedByteLimit(bool nonAscii) {
        string name = BoundaryName(nonAscii, extraBytes: 0);
        Assert.Equal(256, System.Text.Encoding.UTF8.GetByteCount(name));

        byte[] cabinet = OneNoteCabinetArchiveWriter.Write(
            new[] { new OneNoteCabinetEntry(name, new byte[] { 1 }) }, 1024);

        Assert.Equal(name.Replace('/', '\\'), Assert.Single(OneNoteCabinetArchiveReader.Read(cabinet, 1024, 1024, 10)).Name);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void RejectsCabinetNamesAbove256EncodedBytes(bool nonAscii) {
        string name = BoundaryName(nonAscii, extraBytes: 1);
        Assert.Equal(257, System.Text.Encoding.UTF8.GetByteCount(name));

        ArgumentException exception = Assert.Throws<ArgumentException>(() =>
            OneNoteCabinetArchiveWriter.Write(new[] { new OneNoteCabinetEntry(name, new byte[] { 1 }) }, 1024));

        Assert.Contains("256 encoded UTF-8 bytes", exception.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void WritesAndValidatesCabinetDataChecksums() {
        byte[] cabinet = OneNoteCabinetArchiveWriter.Write(
            new[] { new OneNoteCabinetEntry("Section.one", new byte[] { 1, 2, 3, 4, 5 }) },
            1024 * 1024);
        int dataOffset = checked((int)BitConverter.ToUInt32(cabinet, 36));

        Assert.NotEqual(0u, BitConverter.ToUInt32(cabinet, dataOffset));
        Assert.Single(OneNoteCabinetArchiveReader.Read(cabinet, 1024, 1024, 10));

        cabinet[dataOffset + 8] ^= 0x01;
        OfficeInvalidFileException exception = Assert.Throws<OfficeInvalidFileException>(() =>
            OneNoteCabinetArchiveReader.Read(cabinet, 1024, 1024, 10));
        Assert.Equal("ONENOTE_CAB_CHECKSUM", exception.Code);
    }

    [Fact]
    public void MsZipCabinetsReadBackAcrossCompressibleAndIncompressibleBlocks() {
        var random = new Random(4099);
        byte[] noise = new byte[70_000];
        random.NextBytes(noise);
        byte[] text = System.Text.Encoding.UTF8.GetBytes(string.Concat(Enumerable.Repeat("OneNote section text ", 5_000)));
        var entries = new[] { new OneNoteCabinetEntry("Notes.one", text), new OneNoteCabinetEntry("Notes_onefiles/a.onebin", noise) };

        byte[] stored = OneNoteCabinetArchiveWriter.Write(entries, 1024 * 1024);
        byte[] compressed = OneNoteCabinetArchiveWriter.Write(entries, 1024 * 1024, OneNotePackageCompression.MsZip);

        Assert.Equal(1, BitConverter.ToUInt16(compressed, 42));
        Assert.True(compressed.Length < stored.Length - text.Length / 2);
        IReadOnlyList<OneNoteCabinetEntry> read = OneNoteCabinetArchiveReader.Read(compressed, 1024 * 1024, 1024 * 1024, 10);
        Assert.Equal(text, read[0].Data);
        Assert.Equal(noise, read[1].Data);
    }

    [Fact]
    public void PackagesCanBeWrittenWithMsZipAndReopen() {
        var notebook = new OneNoteNotebook { Name = "Packed" };
        var section = new OneNoteSection { Name = "Notes" };
        var page = new OneNotePage { Title = "Compressed" };
        var outline = new OneNoteOutline();
        outline.Children.Add(new OneNoteParagraph { Runs = { new OneNoteTextRun { Text = string.Concat(Enumerable.Repeat("repeated text ", 2_000)) } } });
        page.Outlines.Add(outline);
        section.Pages.Add(page);
        notebook.Sections.Add(section);

        byte[] stored = OneNotePackageWriter.Write(notebook);
        byte[] compressed = OneNotePackageWriter.Write(notebook, new OneNoteSaveOptions { PackageCompression = OneNotePackageCompression.MsZip });

        Assert.True(compressed.Length < stored.Length);
        OneNoteNotebook reopened = OneNotePackageReader.Read(new MemoryStream(compressed), "notebook.onepkg");
        Assert.Equal("Compressed", Assert.Single(Assert.Single(reopened.Sections).Pages).Title);
    }

    [Fact]
    public void RejectsCabinetOutputBeyondInMemoryCapacityBeforeNarrowing() {
        long cabinetSize = (long)int.MaxValue + 1;

        IOException exception = Assert.Throws<IOException>(() =>
            OneNoteCabinetArchiveWriter.GetOutputCapacity(cabinetSize, uint.MaxValue));

        Assert.Contains("supported in-memory size", exception.Message);
    }

    private static string BoundaryName(bool nonAscii, int extraBytes) =>
        new string('a', 121) + "/" + new string('b', (nonAscii ? 128 : 130) + extraBytes) + (nonAscii ? "\u0105" : "") + ".one";
}
