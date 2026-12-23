using OfficeIMO.Reader;
using OfficeIMO.Reader.Archives;

namespace OfficeIMO.Archives.Tests;

public sealed class RpmPackageTests {
    private static readonly string[] Files = {
        "etc/sample.conf", "usr/share/sample", "usr/share/sample/alias.txt", "usr/share/sample/current", "usr/share/sample/empty",
        "usr/share/sample/readme.txt"
    };
    // The sample payload as LZMA-alone, made with xz --format=lzma, because the library does not write that format.
    private const string LzmaPayload = "XQAAAAT//////////wAYDd0EY5xyG3ahwCjxdlgwtMSw5vtcG3NXhTkAsn6lnFvzMxJWpLcLD2l9JkDSoJ4uVL77XxV63M6mCgVm5btznl7oe354qp0EaYC+IgvbA2UF5yykv03e0VLalJGnSsppfpMZk+IsT58p3Jq7JvAeu0p2k3RlaIeCxjQQTkW6Gd+o3zBEKLNkr/Vaf8yzyBwkSRiTRUAGApbd6htcJiyTVyg2jn8wM3YOUekeBDmuI6xb6lNonDWz/mQduW9A3lKiYXIjX5HLJAyH0INOOwML0p/6//jA";

    private static RpmFixture Fixture(string compression) {
        var fixture = new RpmFixture { Compressor = compression };
        if (compression == "lzma") fixture.Compress = _ => Convert.FromBase64String(LzmaPayload);
        else {
            ArchiveCompression method = compression switch {
                "gzip" => ArchiveCompression.GZip, "bzip2" => ArchiveCompression.BZip2, "xz" => ArchiveCompression.Xz,
                "zstd" => ArchiveCompression.Zstandard, _ => ArchiveCompression.Stored
            };
            fixture.Compress = data => RpmFixture.Pack(data, method);
        }
        return fixture;
    }

    [Theory]
    [InlineData("gzip", false)]
    [InlineData("bzip2", false)]
    [InlineData("xz", false)]
    [InlineData("lzma", false)]
    [InlineData("zstd", false)]
    [InlineData("none", false)]
    // Packages with files above 4 GiB, and all version 6 packages, only number their payload records.
    [InlineData("zstd", true)]
    public void PayloadFilesAreDescribedVerifiedAndExtractedForEveryCompression(string compression, bool stripped) {
        RpmFixture fixture = Fixture(compression);
        fixture.Stripped = stripped;
        using var output = new ArchiveFixtures();
        string path = output.Package(fixture.Build());
        using (var archive = ArchiveReader.Open(path)) {
            Assert.Equal(ArchiveFormat.Rpm, archive.Format);
            Assert.Equal(Files, archive.Entries.Select(entry => entry.Path));
            Assert.Equal(Files, archive.GetPortablePaths());
            Assert.All(archive.Entries, entry => {
                Assert.Equal("root", entry.Owner!.UserName);
                Assert.Equal("wheel", entry.Owner.GroupName);
                Assert.Equal(RpmFixture.Time, entry.LastWriteTime);
            });
            Assert.Equal(new[] { ArchiveEntryKind.File, ArchiveEntryKind.Directory, ArchiveEntryKind.HardLink, ArchiveEntryKind.SymbolicLink,
                ArchiveEntryKind.File, ArchiveEntryKind.File }, archive.Entries.Select(entry => entry.Kind));
            Assert.Equal(archive.Entries[5].RawName, archive.Entries[2].LinkTarget);
            Assert.Equal("readme.txt", archive.Entries[3].LinkTarget);
            Assert.Equal(0x1a4, archive.Entries[5].UnixMode);
            using (var text = new StreamReader(archive.OpenRead(5))) Assert.Equal(RpmFixture.Text, text.ReadToEnd());

            ArchiveVerificationResult result = archive.Verify(new[] { 0, 4, 5 });
            Assert.All(result.Members, member => {
                Assert.Equal(ArchiveVerificationStatus.Verified, member.Status);
                Assert.True(member.IntegrityChecks.HasFlag(ArchiveIntegrityChecks.Digest));
            });
        }

        ArchiveExtractionResult extracted = ArchiveReader.Extract(path, output.Destination, new() { Links = ArchiveExtractionLink.Skip });
        Assert.Equal(new[] { "etc/sample.conf", "usr/share/sample/empty", "usr/share/sample/readme.txt" }, extracted.Files.Select(file => file.RelativePath));
        Assert.Equal(RpmFixture.Text, File.ReadAllText(Path.Combine(output.Destination, "usr", "share", "sample", "readme.txt")));
    }

    [Fact]
    public void MetadataComesFromTheHeadersWithoutReadingThePayload() {
        // The payload is damaged, which opening reports and a metadata read does not reach.
        byte[] package = new RpmFixture { DamagePayload = payload => payload[payload.Length / 2] ^= 1 }.Build();
        Assert.Throws<OfficeInvalidFileException>(() => ArchiveReader.Open(new MemoryStream(package)));
        LinuxPackageMetadata metadata = ArchiveReader.ReadLinuxPackageMetadata(new MemoryStream(package));

        Assert.Equal(ArchiveFormat.Rpm, metadata.Format);
        Assert.Equal(("sample", "1.2.3", "4.fc40", 2L, "2:1.2.3-4.fc40", "x86_64"),
            (metadata.Name, metadata.Version, metadata.Release, metadata.Epoch, metadata.FullVersion, metadata.Architecture));
        Assert.Equal(("A sample package", RpmFixture.Description, "MIT", "Sample Vendor"),
            (metadata.Summary, metadata.Description, metadata.License, metadata.Vendor));
        Assert.False(metadata.IsSourcePackage);
        Assert.Equal("sample-1.2.3-4.fc40.src.rpm", metadata.SourcePackage);
        Assert.Equal(RpmFixture.Time, metadata.BuildTime);
        Assert.Equal(ArchiveCompression.GZip, metadata.PayloadCompression);
        Assert.Equal(new[] { "/etc/sample.conf" }, metadata.ConfigurationFiles);
        Assert.Equal(new[] { "Requires /bin/sh", "Requires libsample (>= 1.0)", "Provides sample (= 2:1.2.3-4.fc40)" },
            metadata.Dependencies.Select(item => item.Kind + " " + item));
        Assert.Equal(new[] { "pre", "post" }, metadata.Scripts.Select(script => script.Name));
        Assert.Equal(RpmFixture.Script, metadata.Scripts[0].Text);
        Assert.Equal(new[] { "/sbin/ldconfig" }, metadata.Scripts[1].Interpreter);
        Assert.Empty(metadata.Scripts[1].Text);
        Assert.True(metadata.IsSigned);
    }

    [Fact]
    public void SourcePackagesHoldBareFileNamesAndMayLeaveOutSources() {
        var fixture = new RpmFixture { Source = true };
        fixture.Items = new() {
            new() { Path = "sample.spec", Content = Encoding.UTF8.GetBytes("Name: sample\n"), Inode = 1 },
            new() { Path = "restricted.tar", Content = new byte[] { 1 }, Omit = true, Inode = 2 }
        };
        byte[] package = fixture.Build();
        using var archive = ArchiveReader.Open(new MemoryStream(package));
        Assert.Equal("sample.spec", Assert.Single(archive.Entries).RawName);
        Assert.True(ArchiveReader.ReadLinuxPackageMetadata(new MemoryStream(package)).IsSourcePackage);
    }

    [Fact]
    public void OneFileThatDoesNotMatchItsDigestIsReportedWithoutHidingTheOthers() {
        var fixture = new RpmFixture();
        fixture.Items[0].Declared = Encoding.UTF8.GetBytes("key=other\n");
        using var output = new ArchiveFixtures();
        string path = output.Package(fixture.Build());
        using var archive = ArchiveReader.Open(path);
        Assert.Equal(new[] { ArchiveVerificationStatus.Invalid, ArchiveVerificationStatus.Verified },
            archive.Verify(new[] { 0, 5 }).Members.Select(member => member.Status));
        Assert.Throws<OfficeInvalidFileException>(() => archive.OpenRead(0));
        Assert.Throws<OfficeInvalidFileException>(() => ArchiveReader.Extract(path, output.Destination, new() { Links = ArchiveExtractionLink.Skip }));
        Assert.False(Directory.Exists(output.Destination));
    }

    [Fact]
    public void PayloadThatDisagreesWithTheHeaderIsRefused() {
        var missing = new RpmFixture();
        missing.Items[4].Omit = true;
        Assert.Throws<OfficeInvalidFileException>(() => ArchiveReader.Open(new MemoryStream(missing.Build())));
        var resized = new RpmFixture();
        resized.Items[0].Declared = new byte[3];
        Assert.Throws<OfficeInvalidFileException>(() => ArchiveReader.Open(new MemoryStream(resized.Build())));
    }

    [Fact]
    public void TruncatedAndDamagedPackagesFailWithDocumentedErrors() {
        // Without digests nothing stops a damaged header before its own bounds checks do.
        byte[] package = new RpmFixture { WithoutDigests = true, Compressor = "none", Compress = data => data }.Build();
        for (int length = 8; length < package.Length; length += 3) {
            byte[] truncated = package.Take(length).ToArray();
            Assert.Throws<OfficeInvalidFileException>(() => ArchiveReader.Open(new MemoryStream(truncated)));
        }
        for (int offset = 4; offset < package.Length; offset++) {
            foreach (byte value in new byte[] { 0xff, 0x00, (byte)(package[offset] ^ 1) }) {
                var damaged = (byte[])package.Clone();
                damaged[offset] = value;
                try {
                    using (var archive = ArchiveReader.Open(new MemoryStream(damaged))) archive.Verify();
                    ArchiveReader.ReadLinuxPackageMetadata(new MemoryStream(damaged));
                } catch (Exception error) when (error is OfficeInvalidFileException or OfficeLimitExceededException or NotSupportedException) {
                }
            }
        }
    }

    [Fact]
    public void ReaderLimitsApplyToHeadersFilesAndDecompressedContent() {
        byte[] package = new RpmFixture().Build();
        void Exceeds(string limit, ArchiveReaderOptions options) =>
            Assert.Equal(limit, Assert.Throws<OfficeLimitExceededException>(() => ArchiveReader.Open(new MemoryStream(package), options)).LimitName);
        Exceeds(nameof(ArchiveReaderOptions.MaxMetadataBytes), new() { MaxMetadataBytes = 1024 });
        Exceeds(nameof(ArchiveReaderOptions.MaxEntryCount), new() { MaxEntryCount = 3 });
        Exceeds(nameof(ArchiveReaderOptions.MaxEntryBytes), new() { MaxEntryBytes = 15 });
        Exceeds(nameof(ArchiveReaderOptions.MaxExpandedBytes), new() { MaxExpandedBytes = 20 });
        Exceeds(nameof(ArchiveReaderOptions.MaxDecompressionWorkBytes), new() { MaxDecompressionWorkBytes = 200 });
        using var source = new CancellationTokenSource();
        source.Cancel();
        Assert.Throws<OperationCanceledException>(() => ArchiveReader.ReadLinuxPackageMetadata(new MemoryStream(package), cancellationToken: source.Token));
    }

    // The header stores a directory once, however many files are in it.
    [Fact]
    public void PathsBuiltFromASharedDirectoryCountAsMetadata() {
        string directory = "/" + new string('d', 1000) + "/";
        var fixture = new RpmFixture();
        fixture.Items = Enumerable.Range(1, 200).Select(index => new RpmFixture.Item { Path = directory + index, Content = new byte[] { 1 }, Inode = index }).ToList();
        byte[] package = fixture.Build();
        Assert.Equal("sample", ArchiveReader.ReadLinuxPackageMetadata(new MemoryStream(package)).Name);
        Assert.Equal(nameof(ArchiveReaderOptions.MaxMetadataBytes), Assert.Throws<OfficeLimitExceededException>(() =>
            ArchiveReader.ReadLinuxPackageMetadata(new MemoryStream(package), new ArchiveReaderOptions { MaxMetadataBytes = 200_000 })).LimitName);
    }

    [Theory]
    [InlineData("/../outside.txt")]
    [InlineData("/usr/../../outside.txt")]
    public void PathsThatLeaveTheDestinationAreRefused(string name) {
        var fixture = new RpmFixture();
        fixture.Items = new() { new() { Path = name, Content = new byte[] { 1 }, Inode = 1 } };
        using var output = new ArchiveFixtures();
        string path = output.Package(fixture.Build());
        Assert.Throws<OfficeInvalidFileException>(() => ArchiveReader.Extract(path, output.Destination));
        Assert.False(Directory.Exists(output.Destination));
    }

    [Fact]
    public void DocumentReaderReadsPayloadFiles() {
        var reader = new OfficeDocumentReaderBuilder().AddPlainTextHandlers().AddArchiveHandler().Build();
        var chunks = reader.Enumerate(new MemoryStream(new RpmFixture().Build()), "sample.rpm", new() { ComputeHashes = false }).ToArray();
        Assert.Contains(chunks, chunk => chunk.Location.Path == "sample.rpm::usr/share/sample/readme.txt" && chunk.Text.Contains("An RPM payload file."));
    }
}
