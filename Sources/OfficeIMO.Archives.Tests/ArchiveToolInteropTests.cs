#if NET8_0_OR_GREATER
using System.Diagnostics;

namespace OfficeIMO.Archives.Tests;

/// <summary>Checks that independent tools accept the writers' output. Opt in with OFFICEIMO_RUN_ARCHIVE_TOOL_INTEROP=1;
/// it needs unzip, tar (GNU tar or bsdtar), gzip, python3, xz, lzip, bzip2 and lz4 on PATH. For Zstandard, set
/// OFFICEIMO_RUN_ZSTANDARD_TOOL_INTEROP=1 and provide zstd and a tar that supports .tar.zst. Set OFFICEIMO_7Z_TOOL for 7z checks or
/// OFFICEIMO_RUN_PACKAGE_ARCHIVE_TOOL_INTEROP=1 for ar and cpio checks. Set OFFICEIMO_BROTLI_TOOL for Brotli checks.
/// Set OFFICEIMO_RUN_RPM_TOOL_INTEROP=1 to read the RPM test files with bsdtar.</summary>
public sealed class ArchiveToolInteropTests {
    [CabExtractFact]
    public void CabExtractReadsLzxFilesAcrossFrameBoundaries() {
        using var fixture = new ArchiveFixtures();
        string cabinet = Path.Combine(fixture.Root, "output.cab");
        byte[] binary = new byte[32768];
        new Random(123).NextBytes(binary);
        byte[] text = Encoding.UTF8.GetBytes(string.Concat(Enumerable.Repeat("document content ", 5000)));
        using (var writer = ArchiveWriter.Create(cabinet, ArchiveFormat.Cab,
            new CabArchiveWriterOptions { Compression = ArchiveCompression.Lzx })) {
            writer.Add(ArchiveWriteEntry.File("binary", binary));
            writer.Add(ArchiveWriteEntry.File("docs/input.txt", text));
            writer.Add(ArchiveWriteEntry.File("empty", Array.Empty<byte>()));
            writer.Complete();
        }

        using (var archive = ArchiveReader.Open(cabinet))
            Assert.All(archive.Entries, entry => Assert.Equal(ArchiveCompression.Lzx, entry.Compression));
        Run(Environment.GetEnvironmentVariable("OFFICEIMO_CABEXTRACT_TOOL")!, "-d", fixture.Destination, cabinet);
        Assert.Equal(binary, File.ReadAllBytes(Path.Combine(fixture.Destination, "binary")));
        Assert.Equal(text, File.ReadAllBytes(Path.Combine(fixture.Destination, "docs", "input.txt")));
        Assert.Empty(File.ReadAllBytes(Path.Combine(fixture.Destination, "empty")));
    }

    private sealed class CabExtractFactAttribute : FactAttribute {
        public CabExtractFactAttribute() {
            if (string.IsNullOrWhiteSpace(Environment.GetEnvironmentVariable("OFFICEIMO_CABEXTRACT_TOOL")))
                Skip = "Set OFFICEIMO_CABEXTRACT_TOOL to the cabextract executable.";
        }
    }

    [ToolInteropFact]
    public void UnzipTarGzipAndPythonAcceptWrittenArchives() {
        using var fixture = new ArchiveFixtures();
        string zip = Path.Combine(fixture.Root, "out.zip");
        string tar = Path.Combine(fixture.Root, "out.tar");
        string tgz = Path.Combine(fixture.Root, "out.tar.gz");
        string gz = Path.Combine(fixture.Root, "readme.txt.gz");
        ArchiveWriteEntry[] entries = ZipArchiveWriterTests.SampleEntries().Append(
            ArchiveWriteEntry.File("docs/" + new string('n', 160) + ".txt", Encoding.UTF8.GetBytes("pax path"))).ToArray();
        TestArchives.Write(ArchiveFormat.Zip, zip, entries);
        TestArchives.Write(ArchiveFormat.Tar, tar, entries);
        TestArchives.Write(new ArchiveFormat(ArchiveContainer.Tar, ArchiveCompression.GZip), tgz, entries);
        using (var output = File.Create(gz)) GZipArchive.Compress(new MemoryStream(ZipArchiveWriterTests.Text), output);

        Run("unzip", "-t", zip);
        Assert.Contains("docs/zażółć-gęślą-jaźń.txt", Run("python3", "-I", "-X", "utf8", "-c",
            "import sys,zipfile; z=zipfile.ZipFile(sys.argv[1]); assert z.testzip() is None; print('\\n'.join(z.namelist()))", zip));
        foreach (string archive in new[] { tar, tgz }) {
            string listing = Run("tar", "-tvf", archive);
            Assert.Contains(new string('n', 160) + ".txt", listing);
            Assert.Equal(Encoding.UTF8.GetString(ZipArchiveWriterTests.Text), Run("tar", "-xOf", archive, "docs/readme.txt"));
        }
        Run("gzip", "-t", gz);
        Assert.Equal(Encoding.UTF8.GetString(ZipArchiveWriterTests.Text), Run("gzip", "-dc", gz));
    }

    [ToolInteropFact]
    public void DeflateLevelsAreReadableThroughTheContainerTools() {
        using var fixture = new ArchiveFixtures();
        byte[] expected = ArchiveDeflateEncoderTests.Sample("text");
        string member = "input.txt";
        ArchiveWriteEntry[] entries = { ArchiveWriteEntry.File(member, expected) };
        string expectedText = Encoding.UTF8.GetString(expected);
        foreach (ArchiveCompressionLevel level in Enum.GetValues<ArchiveCompressionLevel>()) {
            string zip = Path.Combine(fixture.Root, level + ".zip");
            string tgz = Path.Combine(fixture.Root, level + ".tar.gz");
            string gzip = Path.Combine(fixture.Root, level + ".gz");
            TestArchives.Write(ArchiveFormat.Zip, zip, entries, new() { CompressionLevel = level });
            TestArchives.Write(ArchiveFormat.TarGZip, tgz, entries, new() { CompressionLevel = level });
            using (var input = new MemoryStream(expected, writable: false))
            using (var output = File.Create(gzip)) GZipArchive.Compress(input, output, new() { CompressionLevel = level });
            Assert.Equal(expectedText, Run("unzip", "-p", zip, member));
            Assert.Equal(expectedText, Run("tar", "-xOf", tgz, member));
            Assert.Equal(expectedText, Run("gzip", "-dc", gzip));
        }
    }

    [ZstandardToolInteropFact]
    public void ZstdAndTarAcceptWrittenFramesAndPaxNames() {
        using var fixture = new ArchiveFixtures();
        string compressed = Path.Combine(fixture.Root, "blocks.zst");
        string decoded = Path.Combine(fixture.Root, "blocks.bin");
        string tar = Path.Combine(fixture.Root, "out.tar.zst");
        byte[] expected = ZstandardWriterTests.MixedBlocks();
        string name = "docs/" + new string('n', 155) + "ą.txt";
        using (var input = new MemoryStream(expected, writable: false))
        using (var output = File.Create(compressed)) ZstandardArchive.Compress(input, output);
        TestArchives.Write(new ArchiveFormat(ArchiveContainer.Tar, ArchiveCompression.Zstandard), tar, new[] {
            ArchiveWriteEntry.File(name, Encoding.UTF8.GetBytes("Zstandard and pax.\n"))
        });

        Run("zstd", "-q", "-d", "-o", decoded, compressed);
        Assert.Equal(expected, File.ReadAllBytes(decoded));
        Run("zstd", "-t", tar);
        Assert.Equal("Zstandard and pax.\n", Run("tar", "-xOf", tar, name));
    }

    [ZstandardToolInteropFact]
    public void ReferenceZstandardReadsEveryWriterLevel() {
        using var fixture = new ArchiveFixtures();
        byte[] expected = ZstandardWriterTests.MixedBlocks();
        foreach (ArchiveCompressionLevel level in Enum.GetValues<ArchiveCompressionLevel>()) {
            string compressed = Path.Combine(fixture.Root, level + ".zst");
            string decoded = Path.Combine(fixture.Root, level + ".bin");
            using (var input = new MemoryStream(expected, writable: false))
            using (var output = File.Create(compressed)) ZstandardArchive.Compress(input, output, level, default);
            Run("zstd", "-q", "-d", "-o", decoded, compressed);
            Assert.Equal(expected, File.ReadAllBytes(decoded));
        }
    }

    [ZstandardToolInteropFact]
    public void ReferenceZstandardReadsDictionaryFramesAndOurTrainedDictionaries() {
        using var fixture = new ArchiveFixtures();
        List<byte[]> records = ZstandardDictionaryTrainingTests.Records(500, seed: 11);
        ZstandardDictionary dictionary = ZstandardDictionary.Train(records.Take(400), maxSize: 8192);
        string dictionaryPath = Path.Combine(fixture.Root, "trained.dict");
        File.WriteAllBytes(dictionaryPath, dictionary.ToBytes());
        byte[] record = records[450];
        string recordPath = Path.Combine(fixture.Root, "record.json");
        File.WriteAllBytes(recordPath, record);
        foreach (ArchiveCompressionLevel level in Enum.GetValues<ArchiveCompressionLevel>()) {
            string compressed = Path.Combine(fixture.Root, level + ".zst");
            string decoded = Path.Combine(fixture.Root, level + ".json");
            File.WriteAllBytes(compressed, ZstandardDictionaryTrainingTests.Compress(record, dictionary, level));
            Run("zstd", "-q", "-d", "-D", dictionaryPath, "-o", decoded, compressed);
            Assert.Equal(record, File.ReadAllBytes(decoded));
        }
        // zstd compresses with the dictionary's tables and repeat offsets, which the reader takes from the same file.
        string reference = Path.Combine(fixture.Root, "reference.zst");
        Run("zstd", "-q", "-19", "-D", dictionaryPath, "-o", reference, recordPath);
        Assert.Equal(record, ZstandardDictionaryTrainingTests.Decompress(File.ReadAllBytes(reference), dictionary));
    }

    [BrotliToolInteropFact]
    public void ReferenceBrotliReadsEveryWriterLevelAndTarWrapper() {
        using var fixture = new ArchiveFixtures();
        string tool = Environment.GetEnvironmentVariable("OFFICEIMO_BROTLI_TOOL")!;
        byte[] expected = BrotliArchiveTests.WriterPayload();
        foreach (ArchiveCompressionLevel level in Enum.GetValues<ArchiveCompressionLevel>()) {
            string compressed = Path.Combine(fixture.Root, level + ".br");
            string decoded = Path.Combine(fixture.Root, level + ".bin");
            using (var input = new MemoryStream(expected, writable: false))
            using (var output = File.Create(compressed)) BrotliArchive.Compress(input, output, level, default);
            Run(tool, "-d", "-o", decoded, compressed);
            Assert.Equal(expected, File.ReadAllBytes(decoded));
        }

        string empty = Path.Combine(fixture.Root, "empty.br");
        using (var output = File.Create(empty)) BrotliArchive.Compress(Stream.Null, output);
        Assert.Empty(Run(tool, "-d", "-c", empty));

        string archive = Path.Combine(fixture.Root, "payload.tar.br");
        string tar = Path.Combine(fixture.Root, "payload.tar");
        var files = new[] { ArchiveWriteEntry.File("docs/note.txt", Encoding.UTF8.GetBytes("Brotli TAR\n")) };
        TestArchives.Write(ArchiveFormat.TarBrotli, archive, files);
        Run(tool, "-d", "-o", tar, archive);
        Assert.Equal("Brotli TAR\n", Run("tar", "-xOf", tar, "docs/note.txt"));
    }

    private sealed class BrotliToolInteropFactAttribute : FactAttribute {
        public BrotliToolInteropFactAttribute() {
            if (string.IsNullOrWhiteSpace(Environment.GetEnvironmentVariable("OFFICEIMO_BROTLI_TOOL")))
                Skip = "Set OFFICEIMO_BROTLI_TOOL to the path to the Brotli CLI.";
        }
    }

    [SevenZipToolInteropFact]
    public void SevenZipReadsTheGeneratedCompressedWims() {
        // The WIM generator stands in for Microsoft's writer, so its XPRESS and LZX output needs a second reader.
        using var fixture = new ArchiveFixtures();
        string tool = Environment.GetEnvironmentVariable("OFFICEIMO_7Z_TOOL")!;
        foreach (string profile in WimTests.Profiles.Select<object[], string>(row => (string)row[0])) {
            WimBuilder builder = WimTests.Builder(profile);
            builder.Images.Add(WimTests.Files().Select(file => new WimNode(file.Key, file.Value)).ToArray());
            string archive = Path.Combine(fixture.Root, profile + ".wim"), destination = Path.Combine(fixture.Root, profile);
            File.WriteAllBytes(archive, builder.Build());
            Run(tool, "x", "-y", "-o" + destination, archive);
            Assert.All(WimTests.Files(), file => Assert.Equal(file.Value, File.ReadAllBytes(Path.Combine(destination, file.Key))));
        }
    }

    [SevenZipToolInteropFact]
    public void SevenZipAcceptsWrittenCopyAndLzma2Members() {
        using var fixture = new ArchiveFixtures();
        const string prefixName = "docs/prefix.txt";
        const string name = "docs/café.txt";
        byte[] expected = Encoding.UTF8.GetBytes(string.Concat(Enumerable.Repeat("7z payload and UTF-16 names.\n", 2500)));
        byte[] prefix = Encoding.UTF8.GetBytes("First nonempty member.\n");
        ArchiveWriteEntry[] entries = {
            ArchiveWriteEntry.File(prefixName, prefix),
            ArchiveWriteEntry.Directory("docs/empty"),
            ArchiveWriteEntry.File("docs/zero.txt", Array.Empty<byte>()),
            ArchiveWriteEntry.File(name, expected)
        };

        string tool = Environment.GetEnvironmentVariable("OFFICEIMO_7Z_TOOL")!;
        foreach (ArchiveCompression method in new[] { ArchiveCompression.Stored, ArchiveCompression.Lzma2 }) {
            foreach ((bool solid, bool header) in new[] { (false, false), (true, false), (false, true), (true, true) }) {
                string profile = method + (solid ? "-solid" : "") + (header ? "-header" : "");
                string archive = Path.Combine(fixture.Root, profile + ".7z");
                string destination = Path.Combine(fixture.Root, profile);
                TestArchives.Write(ArchiveFormat.SevenZip, archive, entries, new SevenZipArchiveWriterOptions { Compression = method, Solid = solid, CompressHeader = header });
                Run(tool, "t", archive);
                Run(tool, "x", "-y", "-o" + destination, archive);
                Assert.Equal(prefix, File.ReadAllBytes(Path.Combine(destination, prefixName)));
                Assert.Equal(expected, File.ReadAllBytes(Path.Combine(destination, name)));
                Assert.Empty(File.ReadAllBytes(Path.Combine(destination, "docs/zero.txt")));
                Assert.True(Directory.Exists(Path.Combine(destination, "docs/empty")));
            }
        }
    }

    [SevenZipToolInteropFact]
    public void SevenZipAcceptsWrittenAesMembersAndEncryptedHeaders() {
        using var fixture = new ArchiveFixtures();
        const string password = "Orbit!Fixture-żółć";
        const string name = "docs/café.txt";
        byte[] expected = Encoding.UTF8.GetBytes(string.Concat(Enumerable.Repeat("Encrypted 7z payload.\n", 2500)));
        byte[] odd = Enumerable.Range(0, 1037).Select(index => (byte)(index * 7)).ToArray();
        ArchiveWriteEntry[] entries = {
            ArchiveWriteEntry.File("docs/odd.bin", odd),
            ArchiveWriteEntry.Directory("docs/empty"),
            ArchiveWriteEntry.File("docs/zero.txt", Array.Empty<byte>()),
            ArchiveWriteEntry.File(name, expected)
        };

        string tool = Environment.GetEnvironmentVariable("OFFICEIMO_7Z_TOOL")!;
        foreach (ArchiveCompression method in new[] { ArchiveCompression.Stored, ArchiveCompression.Lzma, ArchiveCompression.Lzma2 }) {
            foreach ((bool solid, bool encryptHeader, bool compressHeader) in new[] {
                (false, false, false), (true, false, false), (false, true, false), (true, true, true) }) {
                string profile = method + (solid ? "-solid" : "") + (encryptHeader ? "-encrypted-header" : "") + (compressHeader ? "-compressed" : "");
                string archive = Path.Combine(fixture.Root, profile + ".7z");
                string destination = Path.Combine(fixture.Root, profile);
                TestArchives.Write(ArchiveFormat.SevenZip, archive, entries, new SevenZipArchiveWriterOptions {
                    Compression = method, Solid = solid, Password = password, EncryptHeader = encryptHeader, CompressHeader = compressHeader
                });
                Assert.Contains("Encrypted = +", Run(tool, "l", "-slt", "-p" + password, archive));
                Run(tool, "t", "-p" + password, archive);
                Run(tool, "x", "-y", "-p" + password, "-o" + destination, archive);
                Assert.Equal(odd, File.ReadAllBytes(Path.Combine(destination, "docs/odd.bin")));
                Assert.Equal(expected, File.ReadAllBytes(Path.Combine(destination, name)));
                Assert.Empty(File.ReadAllBytes(Path.Combine(destination, "docs/zero.txt")));
                Assert.True(Directory.Exists(Path.Combine(destination, "docs/empty")));
            }
        }
    }

    [SevenZipToolInteropFact]
    public void CabMsZipLevelsAreReadableThroughAnIndependentExtractor() {
        using var fixture = new ArchiveFixtures();
        byte[] expected = ArchiveDeflateEncoderTests.Sample("text");
        string tool = Environment.GetEnvironmentVariable("OFFICEIMO_7Z_TOOL")!;
        foreach (ArchiveCompressionLevel level in Enum.GetValues<ArchiveCompressionLevel>()) {
            string cabinet = Path.Combine(fixture.Root, level + ".cab");
            TestArchives.Write(ArchiveFormat.Cab, cabinet, new[] { ArchiveWriteEntry.File("input.txt", expected) },
                new() { CompressionLevel = level });
            Assert.Equal(Encoding.UTF8.GetString(expected), Run(tool, "x", "-so", cabinet, "input.txt"));
        }
    }

    [SevenZipToolInteropFact]
    public void ReferenceExtractorReadsLzmaModesAtEveryLevel() {
        using var fixture = new ArchiveFixtures();
        byte[] input = ArchiveDeflateEncoderTests.Sample("text");
        string tool = Environment.GetEnvironmentVariable("OFFICEIMO_7Z_TOOL")!;
        foreach (ArchiveCompressionLevel level in Enum.GetValues<ArchiveCompressionLevel>()) {
            foreach (ArchiveCompression method in new[] { ArchiveCompression.Lzma, ArchiveCompression.Lzma2 }) {
                string archive = Path.Combine(fixture.Root, level + "-" + method + ".7z");
                const string second = "Second nonempty folder.\n";
                TestArchives.Write(ArchiveFormat.SevenZip, archive, new[] {
                    ArchiveWriteEntry.File("input.txt", input),
                    ArchiveWriteEntry.File("second.txt", Encoding.UTF8.GetBytes(second))
                }, new SevenZipArchiveWriterOptions { Compression = method, CompressionLevel = level });
                Assert.Equal(Encoding.UTF8.GetString(input), Run(tool, "x", "-so", archive, "input.txt"));
                Assert.Equal(second, Run(tool, "x", "-so", archive, "second.txt"));
            }
        }
    }

    [ToolInteropFact]
    public void ReferenceXzReadsEveryWriterLevel() {
        using var fixture = new ArchiveFixtures();
        byte[] input = ArchiveDeflateEncoderTests.Sample("text");
        foreach (ArchiveCompressionLevel level in Enum.GetValues<ArchiveCompressionLevel>()) {
            string archive = Path.Combine(fixture.Root, level + ".xz");
            using (var source = new MemoryStream(input, writable: false))
            using (var output = File.Create(archive)) XzArchive.Compress(source, output, level, default);
            Assert.Equal(Encoding.UTF8.GetString(input), Run("xz", "-dc", archive));
        }
    }

    [ToolInteropFact]
    public void ReferenceLzipReadsEveryWriterLevelAndTarWrapper() {
        using var fixture = new ArchiveFixtures();
        byte[] input = LzipArchiveWriterTests.Input();
        foreach (ArchiveCompressionLevel level in Enum.GetValues<ArchiveCompressionLevel>()) {
            string archive = Path.Combine(fixture.Root, level + ".lz");
            using (var source = new MemoryStream(input, writable: false))
            using (var output = File.Create(archive)) LzipArchive.Compress(source, output, level);
            Run("lzip", "-t", archive);
            Run("lzip", "-d", "-k", archive);
            Assert.Equal(input, File.ReadAllBytes(Path.Combine(fixture.Root, level.ToString())));
        }
        string tarLz = Path.Combine(fixture.Root, "out.tar.lz");
        TestArchives.Write(new ArchiveFormat(ArchiveContainer.Tar, ArchiveCompression.Lzip), tarLz, ZipArchiveWriterTests.SampleEntries());
        Run("lzip", "-d", "-k", tarLz);
        Assert.Equal(Encoding.UTF8.GetString(ZipArchiveWriterTests.Text), Run("tar", "-xOf", Path.Combine(fixture.Root, "out.tar"), "docs/readme.txt"));
    }

    [SevenZipToolInteropFact]
    public void SevenZipReadsSplitZipVolumesAndNumberedSlices() {
        using var fixture = new ArchiveFixtures();
        string tool = Environment.GetEnvironmentVariable("OFFICEIMO_7Z_TOOL")!;
        var options = new ArchiveWriterOptions { VolumeSize = ArchiveWriterOptions.MinimumVolumeSize };
        string zip = Path.Combine(fixture.Root, "set.zip");
        TestArchives.Write(ArchiveFormat.Zip, zip, ArchiveVolumeWriterTests.Entries(), options);
        string tar = Path.Combine(fixture.Root, "set.tar.gz");
        TestArchives.Write(ArchiveFormat.TarGZip, tar, ArchiveVolumeWriterTests.Entries(), options);
        Assert.True(File.Exists(Path.Combine(fixture.Root, "set.z02")));

        Run(tool, "x", "-y", "-o" + Path.Combine(fixture.Root, "zip"), zip);
        // 7-Zip joins the numbered slices and removes the gzip layer in one step.
        Run(tool, "x", "-y", "-o" + Path.Combine(fixture.Root, "slices"), tar + ".001");
        Run(tool, "x", "-y", "-o" + Path.Combine(fixture.Root, "tar"), Path.Combine(fixture.Root, "slices", "set.tar"));
        foreach (string folder in new[] { "zip", "tar" }) {
            string root = Path.Combine(fixture.Root, folder);
            Assert.Equal(150_000, new FileInfo(Path.Combine(root, "data", "a.bin")).Length);
            Assert.Equal("Split across volumes.\n", File.ReadAllText(Path.Combine(root, "notes.txt")));
        }
    }

    private sealed class SevenZipToolInteropFactAttribute : FactAttribute {
        public SevenZipToolInteropFactAttribute() {
            if (string.IsNullOrWhiteSpace(Environment.GetEnvironmentVariable("OFFICEIMO_7Z_TOOL")))
                Skip = "Set OFFICEIMO_7Z_TOOL to the executable path of an independent 7-Zip reader.";
        }
    }

    [PackageToolInteropFact]
    public void GnuArAndCpioReadTheManagedWriterArtifacts() {
        using var fixture = new ArchiveFixtures();
        string ar = Path.Combine(fixture.Root, "out.a");
        TestArchives.Write(ArchiveFormat.Ar, ar, PackageContainerWriterTests.ArEntries());
        Assert.Contains(PackageContainerWriterTests.ArLongName, Run("ar", "t", ar));
        Assert.Equal(PackageContainerWriterTests.Payload, Run("ar", "p", ar, PackageContainerWriterTests.ArLongName));
        foreach (CpioArchiveFormat format in Enum.GetValues<CpioArchiveFormat>()) {
            string cpio = Path.Combine(fixture.Root, format + ".cpio");
            TestArchives.Write(ArchiveFormat.Cpio, cpio, PackageContainerWriterTests.CpioEntries(), new CpioArchiveWriterOptions { Format = format });
            Assert.Contains(PackageContainerWriterTests.CpioName, Run("cpio", "-it", "--quiet", "-F", cpio));
            Assert.Equal(PackageContainerWriterTests.Payload,
                Run("cpio", "-i", "--to-stdout", "--quiet", "-F", cpio, PackageContainerWriterTests.CpioName));
        }
    }

    [ToolInteropFact]
    public void ReferenceBlockCodecsReadEveryWriterLevel() {
        using var fixture = new ArchiveFixtures();
        byte[] input = ArchiveDeflateEncoderTests.Sample("text");
        foreach (ArchiveCompressionLevel level in Enum.GetValues<ArchiveCompressionLevel>()) {
            string bzip2 = Path.Combine(fixture.Root, level + ".bz2");
            string lz4 = Path.Combine(fixture.Root, level + ".lz4");
            string decoded = Path.Combine(fixture.Root, level + ".bin");
            using (var output = File.Create(bzip2)) BZip2Archive.Compress(new MemoryStream(input), output, level, default);
            using (var output = File.Create(lz4)) Lz4Archive.Compress(new MemoryStream(input), output, level, default);
            Assert.Equal(Encoding.UTF8.GetString(input), Run("bzip2", "-dc", bzip2));
            Run("lz4", "-q", "-d", lz4, decoded);
            Assert.Equal(input, File.ReadAllBytes(decoded));
        }
    }

    [ToolInteropFact]
    public void ReferenceLz4ReadsLinkedRawHistoryAndTarWrapper() {
        using var fixture = new ArchiveFixtures();
        byte[] input = Lz4ArchiveWriterTests.LinkedBlockInput();
        string linked = Path.Combine(fixture.Root, "linked.lz4");
        string decoded = Path.Combine(fixture.Root, "linked.bin");
        using (var output = File.Create(linked))
            Lz4Archive.Compress(new MemoryStream(input, writable: false), output);
        Run("lz4", "-q", "-d", linked, decoded);
        Assert.Equal(input, File.ReadAllBytes(decoded));

        string archive = Path.Combine(fixture.Root, "member.tar.lz4");
        string tar = Path.Combine(fixture.Root, "member.tar");
        byte[] expected = Encoding.UTF8.GetBytes("TAR with an explicit compression level.\n");
        TestArchives.Write(ArchiveFormat.TarLz4, archive, new[] { ArchiveWriteEntry.File("member.txt", expected) },
            new() { CompressionLevel = ArchiveCompressionLevel.Fastest });
        Run("lz4", "-q", "-d", archive, tar);
        Assert.Equal(Encoding.UTF8.GetString(expected), Run("tar", "-xOf", tar, "member.txt"));
    }

    [IsoToolInteropFact]
    public void BsdtarAndAppleDiskImagesReadTheWrittenIsoViews() {
        using var fixture = new ArchiveFixtures();
        string image = Path.Combine(fixture.Root, "officeimo.iso");
        TestArchives.Write(ArchiveFormat.Iso9660, image, Iso9660Tests.WriterEntries());
        string rr = Run("bsdtar", "-tf", image).Normalize(NormalizationForm.FormC);
        Assert.Contains(new string('n', 248) + "é.txt", rr);
        Assert.Equal("ISO interop\n", Run("bsdtar", "-xOf", image, "docs/Résumé.txt"));
        string joliet = Run("bsdtar", "--options", "iso9660:!rockridge", "-tf", image).Normalize(NormalizationForm.FormC);
        Assert.Contains("docs/Résumé.txt", joliet);

        if (!OperatingSystem.IsMacOS()) return;
        string mount = Path.Combine(fixture.Root, "mounted");
        Directory.CreateDirectory(mount);
        Run("/usr/bin/hdiutil", "attach", "-readonly", "-nobrowse", "-noverify", "-mountpoint", mount, image);
        try {
            Assert.Equal("ISO interop\n", File.ReadAllText(Path.Combine(mount, "docs", "Résumé.txt")));
            Assert.True(Directory.Exists(Path.Combine(mount, "empty")));
        } finally {
            Run("/usr/bin/hdiutil", "detach", mount);
        }
    }

    [RpmToolInteropFact]
    public void BsdtarReadsTheTestRpmFilesTheSameWay() {
        using var fixture = new ArchiveFixtures();
        foreach (ArchiveCompression compression in new[] { ArchiveCompression.Stored, ArchiveCompression.GZip, ArchiveCompression.BZip2,
                     ArchiveCompression.Xz, ArchiveCompression.Zstandard }) {
            string package = Path.Combine(fixture.Root, compression + ".rpm");
            File.WriteAllBytes(package, new RpmFixture { Compress = data => RpmFixture.Pack(data, compression) }.Build());
            using var archive = ArchiveReader.Open(package);
            Assert.Equal(archive.Entries.Select(entry => entry.RawName),
                Run("bsdtar", "-tf", package).Split(new[] { '\n' }, StringSplitOptions.RemoveEmptyEntries).Select(name => name.TrimEnd('/')));
            Assert.Equal(RpmFixture.Text, Run("bsdtar", "-xOf", package, "./usr/share/sample/readme.txt"));
        }
    }

    private sealed class RpmToolInteropFactAttribute : FactAttribute {
        public RpmToolInteropFactAttribute() {
            if (Environment.GetEnvironmentVariable("OFFICEIMO_RUN_RPM_TOOL_INTEROP") != "1")
                Skip = "Set OFFICEIMO_RUN_RPM_TOOL_INTEROP=1 to read the RPM test files with bsdtar.";
        }
    }

    private sealed class IsoToolInteropFactAttribute : FactAttribute {
        public IsoToolInteropFactAttribute() {
            if (Environment.GetEnvironmentVariable("OFFICEIMO_RUN_ISO_TOOL_INTEROP") != "1")
                Skip = "Set OFFICEIMO_RUN_ISO_TOOL_INTEROP=1 to check the written image with bsdtar and, on macOS, hdiutil.";
        }
    }

    private static string Run(string tool, params string[] arguments) {
        var start = new ProcessStartInfo(tool) { RedirectStandardOutput = true, RedirectStandardError = true, UseShellExecute = false,
            StandardOutputEncoding = Encoding.UTF8 };
        foreach (string argument in arguments) start.ArgumentList.Add(argument);
        // Tools such as bsdtar print non-ASCII names as octal escapes unless the locale is UTF-8.
        start.Environment["LC_ALL"] = "en_US.UTF-8";
        using Process process = Process.Start(start)!;
        string output = process.StandardOutput.ReadToEnd();
        string error = process.StandardError.ReadToEnd();
        process.WaitForExit();
        Assert.True(process.ExitCode == 0, tool + " failed (" + process.ExitCode + "): " + error + output);
        return output;
    }

    private sealed class ZstandardToolInteropFactAttribute : FactAttribute {
        public ZstandardToolInteropFactAttribute() {
            if (Environment.GetEnvironmentVariable("OFFICEIMO_RUN_ZSTANDARD_TOOL_INTEROP") != "1")
                Skip = "Set OFFICEIMO_RUN_ZSTANDARD_TOOL_INTEROP=1 to check output with zstd and a tar that supports .tar.zst.";
        }
    }

    private sealed class PackageToolInteropFactAttribute : FactAttribute {
        public PackageToolInteropFactAttribute() {
            if (Environment.GetEnvironmentVariable("OFFICEIMO_RUN_PACKAGE_ARCHIVE_TOOL_INTEROP") != "1")
                Skip = "Set OFFICEIMO_RUN_PACKAGE_ARCHIVE_TOOL_INTEROP=1 to check the output with GNU ar and cpio.";
        }
    }

    private sealed class ToolInteropFactAttribute : FactAttribute {
        public ToolInteropFactAttribute() {
            if (Environment.GetEnvironmentVariable("OFFICEIMO_RUN_ARCHIVE_TOOL_INTEROP") != "1")
                Skip = "Set OFFICEIMO_RUN_ARCHIVE_TOOL_INTEROP=1 to check the output with unzip, tar, gzip, python3, xz, bzip2 and lz4.";
        }
    }
}
#endif
