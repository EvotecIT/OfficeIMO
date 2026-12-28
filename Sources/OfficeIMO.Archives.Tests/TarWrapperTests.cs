namespace OfficeIMO.Archives.Tests;

public sealed class TarWrapperTests {
    [Theory]
    [InlineData("archive.tar.zst", nameof(ArchiveFormat.TarZstandard))]
    [InlineData("archive.tar.xz", nameof(ArchiveFormat.TarXz))]
    [InlineData("archive.tar.lz", nameof(ArchiveFormat.TarLzip))]
    [InlineData("archive.tar.lz4", nameof(ArchiveFormat.TarLz4))]
    public void CompressedTarsReadListAndExtractLikePlainTar(string fixture, string formatName) {
        ArchiveFormat format = ArchiveTestFormats.Named(formatName);
        IReadOnlyList<ArchiveMemberData> expected = ArchiveFormatReader.ReadTar(ReadFixture("archive.tar"));
        IReadOnlyList<ArchiveMemberData> files = ArchiveFormatReader.ReadTar(ReadFixture(fixture));
        Assert.Equal(expected.Select(file => file.RelativePath), files.Select(file => file.RelativePath));
        for (int index = 0; index < files.Count; index++) Assert.Equal(expected[index].Data, files[index].Data);

        TarArchiveEntry link = ArchiveFormatReader.ListTar(new MemoryStream(ReadFixture(fixture))).Single(entry => entry.Kind == ArchiveEntryKind.SymbolicLink);
        Assert.Equal("text.txt", link.LinkTarget);

        using var output = new ArchiveFixtures();
        string package = Path.Combine(output.Root, fixture);
        File.WriteAllBytes(package, ReadFixture(fixture));
        ArchiveExtractionResult result = ArchiveReader.Extract(package, output.Destination,
            new ArchiveExtractionOptions { IncludeFile = name => !name.Contains("link") });
        Assert.Equal(format, result.Format);
        Assert.Equal(expected.Select(file => file.RelativePath), result.Files.Select(file => file.RelativePath).OrderBy(path => path, StringComparer.Ordinal));
        Assert.Equal(expected.Single(file => file.RelativePath == "docs/mixed.bin").Data, File.ReadAllBytes(Path.Combine(output.Destination, "docs", "mixed.bin")));
    }

    [Fact]
    public void TarSplitAcrossGZipMembersReadsLikeOneMemberAndEveryTrailerIsChecked() {
        byte[] tar = ReadFixture("archive.tar");
        int half = tar.Length / 2;
        byte[] first = GZipMember(tar, 0, half), second = GZipMember(tar, half, tar.Length - half);
        IReadOnlyList<ArchiveMemberData> expected = ArchiveFormatReader.ReadTar(tar);
        foreach (byte[] package in new[] { GZipMember(tar, 0, tar.Length), first.Concat(second).ToArray() }) {
            IReadOnlyList<ArchiveMemberData> files = ArchiveFormatReader.ReadTar(package);
            Assert.Equal(expected.Select(file => file.RelativePath), files.Select(file => file.RelativePath));
            for (int index = 0; index < files.Count; index++) Assert.Equal(expected[index].Data, files[index].Data);

            package[package.Length - 8] ^= 1;
            Assert.Throws<OfficeInvalidFileException>(() => ArchiveFormatReader.ReadTar(package));
        }
    }

    [Theory]
    [InlineData(300 * 1024, 1, false)]
    [InlineData(3 * 1024 * 1024, 1, false)]
    [InlineData(3 * 1024 * 1024, 2, false)]
    [InlineData(9 * 1024 * 1024, 1, false)]
    // More than is held in memory for so little compressed data.
    [InlineData(9 * 1024 * 1024, 1, true)]
    [InlineData(9 * 1024 * 1024, 3, true)]
    public void ZstandardTarsOfAnySizeAndFrameCountReadLikePlainTar(int size, int frames, bool repetitive) {
        var random = new Random(size);
        var tar = new MemoryStream();
        using (ArchiveWriter writer = ArchiveWriter.Create(tar, ArchiveFormat.Tar)) {
            for (int index = 0, left = size; left > 0; index++) {
                var data = new byte[Math.Min(left, 1 + random.Next(size / 4))];
                for (int position = 0; position < data.Length; position++) data[position] = repetitive ? (byte)(position >> 12) : (byte)random.Next(position % 4096 < 2048 ? 4 : 200);
                writer.Add(ArchiveWriteEntry.File("file" + index.ToString("D3"), data));
                left -= data.Length;
            }
        }
        byte[] plain = tar.ToArray();
        MemoryStream undeclared = new(), declared = new();
        for (int frame = 0; frame < frames; frame++) {
            int start = frame * (plain.Length / frames), end = frame == frames - 1 ? plain.Length : start + plain.Length / frames;
            var packed = new MemoryStream();
            ZstandardArchive.Compress(new MemoryStream(plain, start, end - start), packed);
            packed.WriteTo(undeclared);
            // The same frame with its content size in the header: a flag, then four bytes after the window descriptor.
            byte[] bytes = packed.ToArray();
            bytes[4] |= 0x80;
            declared.Write(bytes, 0, 6);
            declared.Write(BitConverter.GetBytes(end - start), 0, 4);
            declared.Write(bytes, 6, bytes.Length - 6);
        }

        IReadOnlyList<ArchiveMemberData> expected = ArchiveFormatReader.ReadTar(plain);
        foreach (byte[] source in new[] { undeclared.ToArray(), declared.ToArray() }) {
            IReadOnlyList<ArchiveMemberData> files = ArchiveFormatReader.ReadTar(source);
            Assert.Equal(expected.Select(file => file.RelativePath), files.Select(file => file.RelativePath));
            for (int index = 0; index < files.Count; index++) Assert.True(expected[index].Data.AsSpan().SequenceEqual(files[index].Data));
            using (ArchiveReader reader = ArchiveReader.Open(new MemoryStream(source))) {
                IReadOnlyList<ArchiveEntryData> read = reader.ReadFiles();
                Assert.Equal(expected.Count, read.Count);
                for (int index = 0; index < read.Count; index++) Assert.True(expected[index].Data.AsSpan().SequenceEqual(read[index].Bytes.Span));
            }

            source[source.Length - 1] ^= 1;
            Assert.Throws<OfficeInvalidFileException>(() => ArchiveFormatReader.ReadTar(source));
        }
    }

    private static byte[] GZipMember(byte[] data, int offset, int count) {
        using var output = new MemoryStream();
        GZipArchive.Compress(new MemoryStream(data, offset, count), output);
        return output.ToArray();
    }

    [Fact]
    public void TarInspectionListsOversizedMembersAndKeepsTheAggregateCheck() {
        using var source = new MemoryStream();
        TestArchives.Write(ArchiveFormat.Tar, source, [
            ArchiveWriteEntry.File("selected.txt", new byte[] { 1, 2 }),
            ArchiveWriteEntry.File("other.bin", new byte[5])
        ]);
        var options = new ArchiveReaderOptions { MaxEntryBytes = 2, MaxExpandedBytes = 7 };

        using var inspection = ArchiveReader.Open(source, options);
        var selectedEntry = Assert.Single(inspection.Entries, entry => entry.RawName == "selected.txt");
        var otherEntry = Assert.Single(inspection.Entries, entry => entry.RawName == "other.bin");
        using var selected = inspection.OpenRead(selectedEntry.Ordinal);
        Assert.Equal(5, otherEntry.Length);
        Assert.Equal(1, selected.ReadByte());
        Assert.Equal(2, selected.ReadByte());
        Assert.Equal(-1, selected.ReadByte());

        var selectedLimit = Assert.Throws<OfficeLimitExceededException>(() =>
            inspection.PlanRead(new[] { otherEntry.Ordinal }));
        Assert.Equal(nameof(ArchiveReaderOptions.MaxEntryBytes), selectedLimit.LimitName);
        var readLimit = Assert.Throws<OfficeLimitExceededException>(() => inspection.OpenRead(otherEntry.Ordinal));
        Assert.Equal(nameof(ArchiveReaderOptions.MaxEntryBytes), readLimit.LimitName);

        options.MaxExpandedBytes = 6;
        var aggregate = Assert.Throws<OfficeLimitExceededException>(() => ArchiveReader.Open(source, options));
        Assert.Equal(nameof(ArchiveReaderOptions.MaxExpandedBytes), aggregate.LimitName);
    }

    [Theory]
    [InlineData(".gz")]
    [InlineData(".br")]
    [InlineData(".lzma")]
    public void ACompressedFileOverTheEntryLimitIsListedButNotRead(string extension) {
        using var fixture = new ArchiveFixtures();
        string path = Path.Combine(fixture.Root, "data" + extension);
        byte[] content = new byte[5000];
        using (FileStream output = File.Create(path)) {
            if (extension == ".gz") GZipArchive.Compress(new MemoryStream(content), output);
            else if (extension == ".br") BrotliArchive.Compress(new MemoryStream(content), output);
            else new MemoryStream(LzmaContainerTests.Fixture("xz-unknown.lzma")).CopyTo(output);
        }
        long length;
        using (var unlimited = ArchiveReader.Open(path)) length = Assert.Single(unlimited.Entries).Length;
        var options = new ArchiveReaderOptions { MaxEntryBytes = length - 1, MaxExpandedBytes = length };

        using var reader = ArchiveReader.Open(path, options);
        Assert.Equal(length, Assert.Single(reader.Entries).Length);
        Assert.Equal(nameof(ArchiveReaderOptions.MaxEntryBytes),
            Assert.Throws<OfficeLimitExceededException>(() => reader.OpenRead(0)).LimitName);

        options.MaxExpandedBytes = length - 1;
        Assert.Equal(nameof(ArchiveReaderOptions.MaxExpandedBytes),
            Assert.Throws<OfficeLimitExceededException>(() => ArchiveReader.Open(path, options)).LimitName);
    }

    [Fact]
    public void TarInspectionChargesActualCompressedWrapperExpansion() {
        using var source = new MemoryStream();
        TestArchives.Write(new ArchiveFormat(ArchiveContainer.Tar, ArchiveCompression.BZip2), source, [
            ArchiveWriteEntry.File("selected.txt", new byte[] { 1, 2 }),
            ArchiveWriteEntry.File("other.bin", new byte[5])
        ]);
        var operation = new ArchiveOperationBudget(new ArchiveOperationLimits { MaxExpandedBytes = 7 });
        var options = new ArchiveReaderOptions {
            MaxEntryBytes = 2, MaxExpandedBytes = 7,
            OperationBudget = operation
        };

        var aggregate = Assert.Throws<OfficeLimitExceededException>(() => ArchiveReader.Open(source, options));

        Assert.Equal("Operation." + nameof(ArchiveReaderOptions.MaxExpandedBytes), aggregate.LimitName);
        Assert.Equal(0, operation.Usage.SelectedBytes);
    }

    [Fact]
    public void DeclaredWindowsAboveTheLimitAreRefused() {
        OfficeLimitExceededException error = Assert.Throws<OfficeLimitExceededException>(() =>
            ArchiveFormatReader.ReadTar(ReadFixture("archive-window128m.tar.zst")));
        Assert.Equal(nameof(ArchiveMemberReadOptions.MaxWindowBytes), error.LimitName);

        IReadOnlyList<ArchiveMemberData> files = ArchiveFormatReader.ReadTar(ReadFixture("archive-window128m.tar.zst"),
            new ArchiveMemberReadOptions { MaxWindowBytes = 128L * 1024 * 1024 });
        Assert.Equal(2, files.Count);

        using var output = new ArchiveFixtures();
        string package = Path.Combine(output.Root, "archive.tar.zst");
        File.WriteAllBytes(package, ReadFixture("archive-window128m.tar.zst"));
        Assert.Throws<OfficeLimitExceededException>(() => ArchiveReader.Extract(package, output.Destination));
        ArchiveExtractionResult result = ArchiveReader.Extract(package, output.Destination,
            new ArchiveExtractionOptions { MaxWindowBytes = 128L * 1024 * 1024, IncludeFile = name => !name.Contains("link") });
        Assert.Equal(ArchiveFormat.TarZstandard, result.Format);
    }

    [Theory]
    [InlineData("archive.tar.zst")]
    [InlineData("archive.tar.xz")]
    [InlineData("archive.tar.lz")]
    public void DecompressedTarIsBoundedByTheExpansionLimit(string fixture) {
        OfficeLimitExceededException error = Assert.Throws<OfficeLimitExceededException>(() =>
            ArchiveFormatReader.ReadTar(ReadFixture(fixture), new ArchiveMemberReadOptions { MaxExpandedBytes = 64 * 1024, MaxEntryCount = 4 }));
        Assert.Equal(nameof(ArchiveMemberReadOptions.MaxExpandedBytes), error.LimitName);
    }

    [Theory]
    [InlineData("archive.tar.zst", "Zstandard")]
    [InlineData("archive.tar.xz", "xz")]
    [InlineData("archive.tar.lz", "lzip")]
    [InlineData("archive.tar.lz4", "LZ4")]
    public void TruncatedCompressedTarsFailWithTheCodecError(string fixture, string codec) {
        byte[] whole = ReadFixture(fixture);
        byte[] truncated = whole.Take(whole.Length / 2).ToArray();
        OfficeInvalidFileException error = Assert.Throws<OfficeInvalidFileException>(() => ArchiveFormatReader.ReadTar(truncated));
        Assert.Contains(codec, error.Message, StringComparison.OrdinalIgnoreCase);
    }

    [Theory]
    [InlineData("IndependentZstandard", "text-level3-check.zst", ".zst", nameof(ArchiveFormat.Zstandard))]
    [InlineData("IndependentXzLzip", "text-preset6-crc64.xz", ".xz", nameof(ArchiveFormat.Xz))]
    [InlineData("IndependentXzLzip", "text-level6.lz", ".lz", nameof(ArchiveFormat.Lzip))]
    public void SingleCompressedFilesExtractUnderThePackageName(string folder, string fixture, string suffix, string formatName) {
        ArchiveFormat format = ArchiveTestFormats.Named(formatName);
        string source = Path.Combine(AppContext.BaseDirectory, "Fixtures", folder);
        using var output = new ArchiveFixtures();
        string package = Path.Combine(output.Root, "harbour-log.txt" + suffix);
        File.Copy(Path.Combine(source, fixture), package);
        ArchiveExtractionResult result = ArchiveReader.Extract(package, output.Destination);
        Assert.Equal(format, result.Format);
        Assert.Equal("harbour-log.txt", Assert.Single(result.Files).RelativePath);
        Assert.Equal(File.ReadAllBytes(Path.Combine(source, "inputs", "text.txt")), File.ReadAllBytes(Path.Combine(output.Destination, "harbour-log.txt")));
        using ArchiveReader inspection = ArchiveReader.Open(package);
        Assert.Equal(format, inspection.Format);
        Assert.Equal("harbour-log.txt", Assert.Single(inspection.Entries).RawName);
        Assert.Throws<NotSupportedException>(() => ArchiveFormatReader.ReadTar(File.ReadAllBytes(package)));
    }

    [Fact]
    public void AllowedFormatsAcceptTheNewFormats() {
        using var output = new ArchiveFixtures();
        string package = Path.Combine(output.Root, "archive.tar.xz");
        File.WriteAllBytes(package, ReadFixture("archive.tar.xz"));
        var budget = new ArchiveOperationBudget();
        Assert.Throws<NotSupportedException>(() => ArchiveReader.Extract(package, output.Destination,
            new ArchiveExtractionOptions { AllowedFormats = new[] { ArchiveFormat.TarGZip }, OperationBudget = budget }));
        Assert.Equal(0, budget.Usage.InputBytes);
        Assert.Equal(0, budget.Usage.DecompressionWorkBytes);
        ArchiveExtractionResult result = ArchiveReader.Extract(package, output.Destination,
            new ArchiveExtractionOptions { AllowedFormats = new[] { ArchiveFormat.TarXz, ArchiveFormat.Lzip }, IncludeFile = name => !name.Contains("link") });
        Assert.Equal(ArchiveFormat.TarXz, result.Format);
    }

    [Fact]
    public void ASingleFileThatStartsWithZeroBlocksIsExtractedAsAFile() {
        // Two zero blocks open an empty TAR only when nothing but zeros follows them.
        byte[] content = new byte[2048].Concat(System.Text.Encoding.ASCII.GetBytes("data after the zeros")).ToArray();
        using var output = new ArchiveFixtures();
        string package = Path.Combine(output.Root, "zeros.bin.xz");
        File.WriteAllBytes(package, XzLzipArchiveTests.UncompressedChunksStream(0x16, content));
        ArchiveExtractionResult result = ArchiveReader.Extract(package, output.Destination);
        Assert.Equal(ArchiveFormat.Xz, result.Format);
        Assert.Equal(content, File.ReadAllBytes(Path.Combine(output.Destination, "zeros.bin")));
        Assert.Throws<NotSupportedException>(() => ArchiveFormatReader.ReadTar(File.ReadAllBytes(package)));

        string empty = Path.Combine(output.Root, "empty.tar.xz");
        File.WriteAllBytes(empty, XzLzipArchiveTests.UncompressedChunksStream(0x16, new byte[10240]));
        string emptyDestination = Path.Combine(output.Root, "empty");
        ArchiveExtractionResult emptyResult = ArchiveReader.Extract(empty, emptyDestination);
        Assert.Equal(ArchiveFormat.TarXz, emptyResult.Format);
        Assert.Empty(emptyResult.Files);

        // Zero-filled content that is not a whole number of blocks is a file, not an empty TAR.
        string zeros = Path.Combine(output.Root, "zeros.dat.xz");
        File.WriteAllBytes(zeros, XzLzipArchiveTests.UncompressedChunksStream(0x16, new byte[1025]));
        string zerosDestination = Path.Combine(output.Root, "zero-file");
        Assert.Equal(ArchiveFormat.Xz, ArchiveReader.Extract(zeros, zerosDestination).Format);
        Assert.Equal(new byte[1025], File.ReadAllBytes(Path.Combine(zerosDestination, "zeros.dat")));
    }

    [Fact]
    public void AZeroPrefixedRawFileWithNonzeroTrailingDataIsNotATarInventory() {
        var content = new byte[2048];
        content[1024] = 1;
        Assert.Throws<NotSupportedException>(() => ArchiveReader.Open(new MemoryStream(content)));
    }

    [Fact]
    public void ASingleCompressedFileStopsAtItsOwnLimitWhileDecoding() {
        // A single file never uses the TAR header allowance: decoding stops near the entry limit, not after the whole file.
        byte[] content = Enumerable.Range(0, 4 * 1024 * 1024).Select(index => (byte)(index % 251 + 1)).ToArray();
        using var output = new ArchiveFixtures();
        string package = Path.Combine(output.Root, "large.bin.xz");
        File.WriteAllBytes(package, XzLzipArchiveTests.UncompressedChunksStream(0x16, content));
        var budget = new ArchiveOperationBudget();
        OfficeLimitExceededException error = Assert.Throws<OfficeLimitExceededException>(() => ArchiveReader.Extract(package,
            output.Destination, new ArchiveExtractionOptions { MaxEntryBytes = 1024, OperationBudget = budget }));
        Assert.Equal(nameof(ArchiveExtractionOptions.MaxEntryBytes), error.LimitName);
        Assert.True(budget.Usage.ExpandedBytes < 1024 * 1024, $"Decoded {budget.Usage.ExpandedBytes} bytes before stopping.");
    }

    [Fact]
    public void APlainTarWhoseFirstNameStartsWithCodecMagicIsStillATar() {
        using var tar = new MemoryStream();
        using (var writer = new TarArchiveWriter(tar, leaveOpen: true)) writer.AddFile("LZIP-notes.txt", new byte[] { 1, 2, 3 });
        byte[] bytes = tar.ToArray();
        Assert.Equal("LZIP-notes.txt", Assert.Single(ArchiveFormatReader.ReadTar(bytes)).RelativePath);

        using var output = new ArchiveFixtures();
        string package = Path.Combine(output.Root, "notes.tar");
        File.WriteAllBytes(package, bytes);
        Assert.Equal(ArchiveFormat.Tar, ArchiveReader.Extract(package, output.Destination).Format);
    }

    [Fact]
    public void ATarOnlyAllowListStillReportsTheWindowLimit() {
        using var output = new ArchiveFixtures();
        string package = Path.Combine(output.Root, "archive.tar.zst");
        File.WriteAllBytes(package, ReadFixture("archive-window128m.tar.zst"));
        OfficeLimitExceededException error = Assert.Throws<OfficeLimitExceededException>(() => ArchiveReader.Extract(package,
            output.Destination, new ArchiveExtractionOptions { AllowedFormats = new[] { ArchiveFormat.TarZstandard } }));
        Assert.Equal(nameof(ArchiveExtractionOptions.MaxWindowBytes), error.LimitName);
    }

    [Fact]
    public void ASingleCompressedFileReadForAHostIsAdmittedAsOneEntry() {
        var budget = new ArchiveOperationBudget();
        byte[] content = System.Text.Encoding.ASCII.GetBytes("one document");
        using var archive = ArchiveReader.Open(new MemoryStream(XzLzipArchiveTests.UncompressedChunksStream(0x16, content)),
            new ArchiveReaderOptions { OperationBudget = budget });
        using var output = new MemoryStream();
        archive.CopyTo(Assert.Single(archive.Entries).Ordinal, output);
        Assert.Equal(content, output.ToArray());
        Assert.Equal(1, budget.Usage.EntryCount);
    }

    [Theory]
    [InlineData(8193, false)]
    [InlineData(8192, true)]
    public void ZerosThatMayStillBeAnEmptyTarAreNotStagedBeyondTheSingleFileLimit(int zeros, bool nonzeroAfter) {
        // An unaligned zero-filled file, or a long zero prefix, stops at the single-file limit with nothing staged.
        using var staged = new MemoryStream();
        var classifier = new TarSource.ClassifyingStream(staged, 1024, nameof(ArchiveMemberReadOptions.MaxEntryBytes));
        var chunk = new byte[4096];
        for (int written = 0; written < zeros; written += chunk.Length) classifier.Write(chunk, 0, Math.Min(chunk.Length, zeros - written));
        OfficeLimitExceededException error = Assert.Throws<OfficeLimitExceededException>(() => {
            if (nonzeroAfter) classifier.Write(new byte[] { 1 }, 0, 1);
            classifier.Complete();
        });
        Assert.Equal(nameof(ArchiveMemberReadOptions.MaxEntryBytes), error.LimitName);
        Assert.Equal(0, staged.Length);
    }

    [Fact]
    public void ZeroPaddingOfAnEmptyTarIsStagedAsItsEndMarker() {
        using var staged = new MemoryStream();
        var classifier = new TarSource.ClassifyingStream(staged, 1024, nameof(ArchiveMemberReadOptions.MaxEntryBytes));
        classifier.Write(new byte[10240], 0, 10240);
        Assert.True(classifier.Complete());
        Assert.Equal(new byte[1024], staged.ToArray());
    }

    [Fact]
    public void ASelectionCallbackThatCancelsSingleFileExtractionPreventsPublication() {
        using var cancellation = new CancellationTokenSource();
        using var output = new ArchiveFixtures();
        byte[] stream = XzLzipArchiveTests.UncompressedChunksStream(0x16, System.Text.Encoding.ASCII.GetBytes("one document"));
        var options = new ArchiveExtractionOptions {
            SourceName = "notes.txt.xz",
            IncludeFile = _ => {
                cancellation.Cancel();
                return false;
            }
        };
        Assert.ThrowsAny<OperationCanceledException>(() => ArchiveReader.Extract(new MemoryStream(stream), output.Destination,
            options, cancellation.Token));
        Assert.False(Directory.Exists(output.Destination));
    }

    private static byte[] ReadFixture(string name) =>
        File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Fixtures", "IndependentTarWrappers", name));
}
