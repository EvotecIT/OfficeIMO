using System.Security.Cryptography;

namespace OfficeIMO.Archives.Tests;

public sealed class DebPackageTests {
    private const string InstalledFile = "usr/share/officeimo/fixture.txt";
    private const string InstalledText = "Debian control and data members stay inert.\n";
    // The dpkg-deb fixture's data.tar, recompressed with xz --format=lzma, because the library does not write that format.
    private const string LzmaData = "XQAAAAT//////////wAXC7wcfQGVwB1KPnkVwswmo14ZJhmUIlnyCktgUw1CrPc5tHxGw/VhMsgYhHpOGxAcrARznoRKVOmJLwbr17ZeS/tqtGcqX1P+bdewsjJKVpAI9pIYXplXecRqUBBVIB8sdxf6OFbClkDGHEPZYB6IyCnxzThwBnYteSq++ZHO0MITvsPyqFfq9VWEuBUosngmtoS9VcxvYg6VKt+vlsWLSfmGZsCs7RUMhrSQWIugdu5htPlf+jYV3QAAwkIppC7kfgWQnAe88Bpw12Wsv0/V8kmJkCe/n/3/swg=";
    private static string Fixture => Path.Combine(AppContext.BaseDirectory, "Fixtures", "IndependentPackages", "debian.deb");
    private static ArchiveReaderOptions AsPackage => new() { OpenPackagesAsInstalledFiles = true };

    [Fact]
    public void DpkgPackageOpensAsArUnlessThePackageViewIsRequested() {
        using (var archive = ArchiveReader.Open(Fixture)) {
            Assert.Equal(ArchiveFormat.Ar, archive.Format);
            Assert.Equal(new[] { "debian-binary", "control.tar.gz", "data.tar.gz" }, archive.Entries.Select(entry => entry.RawName));
        }
        using var package = ArchiveReader.Open(Fixture, AsPackage);
        Assert.Equal(ArchiveFormat.Deb, package.Format);
        Assert.Equal(new[] { null, "usr", "usr/share", "usr/share/officeimo", InstalledFile }, package.GetPortablePaths());
        using (var text = new StreamReader(package.OpenRead(4))) Assert.Equal(InstalledText, text.ReadToEnd());

        using var output = new ArchiveFixtures();
        ArchiveExtractionResult extracted = ArchiveReader.Extract(Fixture, output.Destination, new() { OpenPackagesAsInstalledFiles = true });
        Assert.Equal(ArchiveFormat.Deb, extracted.Format);
        Assert.Equal(InstalledFile, Assert.Single(extracted.Files).RelativePath);

        LinuxPackageMetadata metadata = ArchiveReader.ReadLinuxPackageMetadata(Fixture);
        Assert.Equal(("officeimo-archive-fixture", "1.0", null, "all", "OfficeIMO"),
            (metadata.Name, metadata.Version, metadata.Release, metadata.Architecture, metadata.Maintainer));
        Assert.Equal("OfficeIMO", metadata.ControlFields["maintainer"]);
    }

    [Theory]
    [InlineData("", ArchiveCompression.Stored)]
    [InlineData(".xz", ArchiveCompression.Xz)]
    [InlineData(".zst", ArchiveCompression.Zstandard)]
    [InlineData(".bz2", ArchiveCompression.BZip2)]
    [InlineData(".lzma", ArchiveCompression.Lzma)]
    public void DataArchiveIsReadInEveryDocumentedCompression(string suffix, ArchiveCompression compression) {
        byte[] data = compression == ArchiveCompression.Lzma ? Convert.FromBase64String(LzmaData)
            : RpmFixture.Pack(Tar(("./" + InstalledFile, InstalledText)), compression);
        byte[] package = Ar(("debian-binary", Bytes("2.0\n")), ("control.tar", Control(("md5sums", Md5(InstalledText) + "  " + InstalledFile + "\n"))),
            ("data.tar" + suffix, data));
        using var archive = ArchiveReader.Open(new MemoryStream(package), AsPackage);
        ArchiveEntry file = Assert.Single(archive.Entries, entry => entry.Kind == ArchiveEntryKind.File);
        using (var text = new StreamReader(archive.OpenRead(file.Ordinal))) Assert.Equal(InstalledText, text.ReadToEnd());
        ArchiveMemberVerification proof = Assert.Single(archive.Verify(new[] { file.Ordinal }).Members);
        Assert.True(proof.IntegrityChecks.HasFlag(ArchiveIntegrityChecks.Digest));
        Assert.Equal(compression, ArchiveReader.ReadLinuxPackageMetadata(new MemoryStream(package)).PayloadCompression);
    }

    [Fact]
    public void StoredFileWithoutADigestIsReadInPlaceFromInsideThePackage() {
        byte[] package = Ar(("debian-binary", Bytes("2.0\n")), ("control.tar", Control()), ("data.tar", Tar(("./a.txt", "first"), ("./b.txt", "second"))));
        using var archive = ArchiveReader.Open(new MemoryStream(package), AsPackage);
        using var text = new StreamReader(archive.OpenRead(1));
        Assert.Equal("second", text.ReadToEnd());
        Assert.Equal(ArchiveIntegrityChecks.Structure, Assert.Single(archive.Verify(new[] { 1 }).Members).IntegrityChecks);
    }

    [Fact]
    public void ControlArchiveSuppliesFieldsRelationsScriptsAndConfigurationFiles() {
        const string control = "Package: sample\nSource: sample-src (1.0)\nVersion: 3:1.2-3-4\nArchitecture: amd64\n"
            + "Maintainer: Someone <someone@example.org>\nInstalled-Size: 12\nPre-Depends: dpkg (>= 1.17)\n"
            + "Depends: libc6 (>= 2.34),\n python3:any | perl,\n  libold (<< 2)\nSection: utils\nX-Custom: kept\n"
            + "Description: Short summary\n First line.\n .\n  Indented line.\n";
        const string script = "#!/bin/sh\nset -e\n";
        byte[] package = Ar(("debian-binary", Bytes("2.0\n")), ("_reserved", Bytes("x")), ("control.tar.gz", RpmFixture.Pack(Tar(("./control", control),
            ("./postinst", script), ("./conffiles", "/etc/sample.conf\nremove-on-upgrade /etc/old.conf\n")), ArchiveCompression.GZip)),
            ("data.tar", Tar(("./etc/sample.conf", "x"))));
        LinuxPackageMetadata metadata = ArchiveReader.ReadLinuxPackageMetadata(new MemoryStream(package));
        Assert.Equal((3L, "1.2-3", "4", "3:1.2-3-4"), (metadata.Epoch, metadata.Version, metadata.Release, metadata.FullVersion));
        Assert.Equal(12 * 1024, metadata.InstalledSize);
        Assert.Null(metadata.License);
        Assert.Equal(("Short summary", "First line.\n\n Indented line."), (metadata.Summary, metadata.Description));
        Assert.Equal(new[] { "Requires libc6 (>= 2.34)", "Requires python3:any | perl", "Requires libold (<< 2)", "PreDepends dpkg (>= 1.17)" },
            metadata.Dependencies.Select(item => item.Kind + " " + item));
        Assert.Equal("kept", metadata.ControlFields["x-custom"]);
        Assert.Equal(("postinst", script), (Assert.Single(metadata.Scripts).Name, metadata.Scripts[0].Text));
        Assert.Equal(new[] { "/etc/sample.conf" }, metadata.ConfigurationFiles);
    }

    [Fact]
    public void FileThatDoesNotMatchMd5sumsIsReportedAndNotExtracted() {
        byte[] package = Ar(("debian-binary", Bytes("2.0\n")), ("control.tar", Control(("md5sums", Md5("other") + "  a.txt\n" + Md5("second") + "  b.txt\n"))),
            ("data.tar", Tar(("./a.txt", "first"), ("./b.txt", "second"))));
        using var output = new ArchiveFixtures();
        string path = output.Package(package);
        using var archive = ArchiveReader.Open(path, AsPackage);
        Assert.Equal(new[] { ArchiveVerificationStatus.Invalid, ArchiveVerificationStatus.Verified }, archive.Verify().Members.Select(member => member.Status));
        Assert.Throws<OfficeInvalidFileException>(() => ArchiveReader.Extract(path, output.Destination, new() { OpenPackagesAsInstalledFiles = true }));
        Assert.False(Directory.Exists(output.Destination));
    }

    [Theory]
    [InlineData("2.0\n", "other.tar", "Package: a\nVersion: 1\n", typeof(OfficeInvalidFileException))]
    [InlineData("3.0\n", "control.tar", "Package: a\nVersion: 1\n", typeof(NotSupportedException))]
    [InlineData("2.0\n", "control.tar.xyz", "Package: a\nVersion: 1\n", typeof(NotSupportedException))]
    [InlineData("2.0\n", "control.tar", "Package: a\n", typeof(OfficeInvalidFileException))]
    [InlineData("2.0\n", "control.tar", "Package: a\nPackage: b\nVersion: 1\n", typeof(OfficeInvalidFileException))]
    [InlineData("2.0\n", "control.tar", " folded: first\n", typeof(OfficeInvalidFileException))]
    public void MalformedPackagesAreRefused(string version, string controlName, string control, Type expected) {
        byte[] package = Ar(("debian-binary", Bytes(version)), (controlName, Tar(("./control", control))), ("data.tar", Tar(("./a", "x"))));
        Assert.Throws(expected, () => ArchiveReader.ReadLinuxPackageMetadata(new MemoryStream(package)));
    }

    [Fact]
    public void ControlArchiveCountsTowardsTheMetadataLimit() {
        byte[] control = RpmFixture.Pack(Tar(("./control", "Package: a\nVersion: 1\nX-Fill: " + new string('x', 200000) + "\n")), ArchiveCompression.GZip);
        byte[] package = Ar(("debian-binary", Bytes("2.0\n")), ("control.tar.gz", control), ("data.tar", Tar(("./a", "x"))));
        var error = Assert.Throws<OfficeLimitExceededException>(() =>
            ArchiveReader.ReadLinuxPackageMetadata(new MemoryStream(package), new() { MaxMetadataBytes = 100000 }));
        Assert.Equal(nameof(ArchiveReaderOptions.MaxMetadataBytes), error.LimitName);
    }

    private static byte[] Bytes(string text) => Encoding.UTF8.GetBytes(text);
    private static string Md5(string text) {
        using var md5 = MD5.Create();
        return RpmFixture.Hex(md5.ComputeHash(Bytes(text)));
    }
    private static byte[] Control(params (string Name, string Text)[] files) =>
        Tar(new[] { ("control", "Package: a\nVersion: 1\n") }.Concat(files).ToArray());
    private static byte[] Tar(params (string Name, string Text)[] files) => Write(ArchiveFormat.Tar, files.Select(file => (file.Name, Bytes(file.Text))));
    private static byte[] Ar(params (string Name, byte[] Content)[] members) => Write(ArchiveFormat.Ar, members);
    private static byte[] Write(ArchiveFormat format, IEnumerable<(string Name, byte[] Content)> files) {
        using var output = new MemoryStream();
        using (var writer = ArchiveWriter.Create(output, format, new ArchiveWriterOptions { LeaveOpen = true })) {
            foreach (var (name, content) in files) writer.Add(ArchiveWriteEntry.File(name.StartsWith("./", StringComparison.Ordinal) ? name.Substring(2) : name, content));
            writer.Complete();
        }
        return output.ToArray();
    }
}
