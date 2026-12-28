namespace OfficeIMO.Archives.Tests;

public sealed class ArchiveFormatNamingTests {
    [Theory]
    [InlineData("site.tar.gz", "TarGZip")]
    [InlineData("SITE.TGZ", "TarGZip")]
    [InlineData("data.tar.Z", "TarUnixCompress")]
    [InlineData("data.Z", "UnixCompress")]
    [InlineData("backup.7z", "SevenZip")]
    [InlineData("image.iso", "Iso9660")]
    [InlineData("install.wim", "Wim")]
    [InlineData("tools.pkg", "Xar")]
    [InlineData("notes.lzma", "LzmaAlone")]
    [InlineData("report.docx", "Zip")]
    [InlineData("OfficeIMO.4.1.0.nupkg", "Zip")]
    public void FileNamesMapToTheFormatTheirExtensionNames(string fileName, string expected) =>
        Assert.Equal(ArchiveFormat.Parse(expected), ArchiveFormat.FromFileName(fileName));

    [Theory]
    [InlineData("volume.z01")]
    [InlineData("report.pdf")]
    [InlineData("archive")]
    public void OtherNamesHaveNoFormat(string fileName) => Assert.Null(ArchiveFormat.FromFileName(fileName));

    [Fact]
    public void ParseAcceptsPropertyNamesIgnoringCaseAndRejectsOthers() {
        Assert.Equal(ArchiveFormat.TarZstandard, ArchiveFormat.Parse("tarzstandard"));
        Assert.Throws<FormatException>(() => ArchiveFormat.Parse("Tar+GZip"));
    }
}
