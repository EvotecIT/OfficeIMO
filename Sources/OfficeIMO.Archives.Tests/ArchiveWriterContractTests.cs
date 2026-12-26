namespace OfficeIMO.Archives.Tests;

public sealed class ArchiveWriterContractTests {
    public static TheoryData<string> Formats() => new() { "zip", "tar", "tar.gz", "tar.zst", "7z", "cpio", "ar", "iso" };

    internal static ArchiveFormat FormatOf(string name) => Format(name);

    private static ArchiveFormat Format(string name) => name switch {
        "zip" => ArchiveFormat.Zip, "tar" => ArchiveFormat.Tar, "tar.gz" => ArchiveFormat.TarGZip, "tar.zst" => ArchiveFormat.TarZstandard,
        "7z" => ArchiveFormat.SevenZip, "cpio" => ArchiveFormat.Cpio, "ar" => ArchiveFormat.Ar, _ => ArchiveFormat.Iso9660
    };

    private static ArchiveWriteEntry[] Entries(string name) {
        byte[] large = new byte[300_000];
        new Random(7).NextBytes(large);
        var files = new List<ArchiveWriteEntry> {
            ArchiveWriteEntry.File(name == "ar" ? "a.txt" : "docs/a.txt", Encoding.UTF8.GetBytes("first\n")),
            ArchiveWriteEntry.File(name == "ar" ? "b.bin" : "docs/b.bin", () => new MemoryStream(large))
        };
        if (name != "ar") files.Insert(0, ArchiveWriteEntry.Directory("docs"));
        return files.ToArray();
    }

    [Theory]
    [MemberData(nameof(Formats))]
    public async Task AsynchronousWritingProducesTheSameBytesAsSynchronousWriting(string name) {
        ArchiveFormat format = Format(name);
        using var expected = new MemoryStream();
        TestArchives.Write(format, expected, Entries(name));

        using var actual = new MemoryStream();
        await using (ArchiveWriter writer = ArchiveWriter.Create(actual, format, new ArchiveWriterOptions { LeaveOpen = true })) {
            foreach (ArchiveWriteEntry entry in Entries(name)) await writer.AddAsync(entry);
            await writer.CompleteAsync();
        }

        Assert.Equal(expected.ToArray(), actual.ToArray());
        actual.Position = 0;
        using ArchiveReader reader = ArchiveReader.Open(actual);
        Assert.Equal(format, reader.Format);
    }

    [Fact]
    public void PathWriterPublishesOnlyAFinishedArchive() {
        using var fixture = new ArchiveFixtures();
        string path = Path.Combine(fixture.Root, "out", "archive.zip");
        using (ArchiveWriter writer = ArchiveWriter.Create(path, ArchiveFormat.Zip)) {
            writer.Add(ArchiveWriteEntry.File("a.txt", new byte[] { 1 }));
            Assert.False(File.Exists(path));
        }
        Assert.True(File.Exists(path));
        Assert.Throws<IOException>(() => ArchiveWriter.Create(path, ArchiveFormat.Zip, new ArchiveWriterOptions { FileConflict = OfficeFileConflictPolicy.Fail }));

        byte[] published = File.ReadAllBytes(path);
        using (ArchiveWriter writer = ArchiveWriter.Create(path, ArchiveFormat.Zip, new ArchiveWriterOptions { MaxOutputBytes = 1024 })) {
            Assert.Equal("MaxOutputBytes", Assert.Throws<OfficeLimitExceededException>(() => {
                writer.Add(ArchiveWriteEntry.File("large.bin", new byte[4096], compression: ArchiveCompression.Stored));
                writer.Complete();
            }).LimitName);
        }
        Assert.Equal(published, File.ReadAllBytes(path));
        using (ArchiveWriter writer = ArchiveWriter.Create(path, ArchiveFormat.Zip)) writer.Add(ArchiveWriteEntry.File("b.txt", new byte[] { 2 }));
        using (ArchiveReader reader = ArchiveReader.Open(path)) Assert.Equal("b.txt", Assert.Single(reader.Entries).Path);

        string failed = Path.Combine(fixture.Root, "out", "failed.zip");
        using (ArchiveWriter writer = ArchiveWriter.Create(failed, ArchiveFormat.Zip)) {
            Assert.Throws<InvalidOperationException>(() => writer.Add(ArchiveWriteEntry.File("bad.txt", () => throw new InvalidOperationException())));
        }
        Assert.False(File.Exists(failed));
        Assert.Equal(new[] { "archive.zip" }, Directory.GetFiles(Path.Combine(fixture.Root, "out")).Select(Path.GetFileName));
    }

    [Theory]
    [MemberData(nameof(Formats))]
    [InlineData("cab")]
    public async Task DisposingAfterACancelledCallKeepsTheExistingFile(string name) {
        using var fixture = new ArchiveFixtures();
        ArchiveFormat format = name == "cab" ? ArchiveFormat.Cab : Format(name);
        string path = Path.Combine(fixture.Root, "archive.bin");
        byte[] existing = { 1, 2, 3 };
        File.WriteAllBytes(path, existing);

        foreach (string call in new[] { "Add", "AddAsync", "Complete", "CompleteAsync" }) {
            using var cancellation = new CancellationTokenSource();
            using (ArchiveWriter writer = ArchiveWriter.Create(path, format)) {
                writer.Add(ArchiveWriteEntry.File("a.txt", new byte[] { 1 }));
                ArchiveWriteEntry large = ArchiveWriteEntry.File("b.bin", () => new CancellingStream(new byte[300_000], cancellation));
                if (call.StartsWith("Complete", StringComparison.Ordinal)) cancellation.Cancel();
                await Assert.ThrowsAnyAsync<OperationCanceledException>(async () => {
                    if (call == "Add") writer.Add(large, cancellation.Token);
                    else if (call == "AddAsync") await writer.AddAsync(large, cancellation.Token);
                    else if (call == "Complete") writer.Complete(cancellation.Token);
                    else await writer.CompleteAsync(cancellation.Token);
                });
                Assert.Throws<InvalidOperationException>(() => writer.Complete());
            }
            Assert.Equal(existing, File.ReadAllBytes(path));
            Assert.Equal(path, Assert.Single(Directory.GetFiles(fixture.Root)));
        }
    }

    // Cancels after its first bytes were read.
    private sealed class CancellingStream(byte[] content, CancellationTokenSource cancellation) : MemoryStream(content) {
        public override int Read(byte[] buffer, int offset, int count) {
            int read = base.Read(buffer, offset, Math.Min(count, 1000));
            cancellation.Cancel();
            return read;
        }
    }

    [Fact]
    public void FailedZipEditKeepsTheArchiveAndDoesNotReportCompletion() {
        using var fixture = new ArchiveFixtures();
        string path = Path.Combine(fixture.Root, "edited.zip");
        using (ArchiveWriter writer = ArchiveWriter.Create(path, ArchiveFormat.Zip))
            writer.Add(ArchiveWriteEntry.File("kept.bin", new byte[4096], compression: ArchiveCompression.Stored));
        byte[] original = File.ReadAllBytes(path);
        var stages = new List<OfficeProgressStage>();

        Assert.Equal("MaxOutputBytes", Assert.Throws<OfficeLimitExceededException>(() => ArchiveEditor.Update(path, edits => edits.Add(ArchiveWriteEntry.File("new.txt", new byte[] { 1 })),
            new ArchiveWriterOptions { MaxOutputBytes = 1024, Progress = new StageRecorder(stages) })).LimitName);

        Assert.Equal(original, File.ReadAllBytes(path));
        Assert.DoesNotContain(OfficeProgressStage.Completed, stages);

        // Cancelling after the last entry still comes before the archive is replaced.
        using var cancellation = new CancellationTokenSource();
        Assert.ThrowsAny<OperationCanceledException>(() => ArchiveEditor.Update(path, edits => edits.Add(ArchiveWriteEntry.File("new.txt", new byte[] { 1 })),
            new ArchiveWriterOptions { Progress = new StageRecorder(stages, cancellation.Cancel) }, cancellationToken: cancellation.Token));
        Assert.Equal(original, File.ReadAllBytes(path));
        Assert.DoesNotContain(OfficeProgressStage.Completed, stages);

        ArchiveEditor.Update(path, edits => edits.Add(ArchiveWriteEntry.File("new.txt", new byte[] { 1 })),
            new ArchiveWriterOptions { Progress = new StageRecorder(stages) });
        Assert.Single(stages, stage => stage == OfficeProgressStage.Completed);
    }

    private sealed class StageRecorder(List<OfficeProgressStage> stages, Action? report = null) : IProgress<OfficeProgress> {
        public void Report(OfficeProgress value) {
            stages.Add(value.Stage);
            report?.Invoke();
        }
    }

    [Fact]
    public void CreateRejectsSingleStreamsMismatchedOptionsAndForeignEntryCompression() {
        Assert.Throws<ArgumentException>(() => ArchiveWriter.Create(new MemoryStream(), ArchiveFormat.GZip));
        Assert.Throws<ArgumentException>(() => ArchiveWriter.Create(new MemoryStream(), ArchiveFormat.Tar, new ZipArchiveWriterOptions()));
        Assert.Throws<ArgumentException>(() => ArchiveWriter.Create(new MemoryStream(), ArchiveFormat.Zip,
            new CabArchiveWriterOptions { Compression = ArchiveCompression.Lzx }));
        Assert.Throws<ArgumentOutOfRangeException>(() => new CabArchiveWriterOptions { Compression = ArchiveCompression.Deflate }.Validate());
        using ArchiveWriter tar = ArchiveWriter.Create(new MemoryStream(), ArchiveFormat.Tar);
        Assert.Throws<NotSupportedException>(() =>
            tar.Add(ArchiveWriteEntry.File("a.txt", new byte[] { 1 }, compression: ArchiveCompression.Deflate)));
    }

    [Fact]
    public void ZipHonoursPerEntryCompressionAndSharedOptions() {
        using var stream = new MemoryStream();
        TestArchives.Write(ArchiveFormat.Zip, stream, new[] {
            ArchiveWriteEntry.File("packed.txt", ZipArchiveWriterTests.Text),
            ArchiveWriteEntry.File("stored.txt", ZipArchiveWriterTests.Text, compression: ArchiveCompression.Stored)
        }, new ArchiveWriterOptions { CompressionLevel = ArchiveCompressionLevel.Fastest });
        stream.Position = 0;
        using ArchiveReader reader = ArchiveReader.Open(stream);
        Assert.Equal(ArchiveCompression.Deflate, reader.Entries.Single(entry => entry.Path == "packed.txt").Compression);
        Assert.Equal(ArchiveCompression.Stored, reader.Entries.Single(entry => entry.Path == "stored.txt").Compression);
    }

    [Fact]
    public void ProgressCountsEntriesAndBytes() {
        var reports = new List<OfficeProgress>();
        var options = new ArchiveWriterOptions { Progress = new SynchronousProgress<OfficeProgress>(reports.Add) };
        TestArchives.Write(ArchiveFormat.Tar, new MemoryStream(), Entries("tar"), options);
        OfficeProgress[] added = reports.Where(report => report.Stage == OfficeProgressStage.Rendering).ToArray();
        Assert.Equal(new[] { 1, 2, 3 }, added.Select(report => report.CompletedCount));
        Assert.Equal("docs/b.bin", added[2].Name);
        Assert.Equal(6 + 300_000, added[2].CompletedBytes);
        Assert.Equal(OfficeProgressStage.Completed, reports[reports.Count - 1].Stage);
        Assert.Equal(3, reports[reports.Count - 1].TotalCount);
    }

    [Fact]
    public void FromDirectoryListsFilesAndFoldersInOrdinalOrder() {
        using var fixture = new ArchiveFixtures();
        string source = Path.Combine(fixture.Root, "source");
        Directory.CreateDirectory(Path.Combine(source, "b"));
        Directory.CreateDirectory(Path.Combine(source, "a", "empty"));
        File.WriteAllBytes(Path.Combine(source, "b", "two.txt"), new byte[] { 2 });
        File.WriteAllBytes(Path.Combine(source, "a", "one.txt"), new byte[] { 1 });
        Assert.Equal(new[] { "a", "a/empty", "a/one.txt", "b", "b/two.txt" },
            ArchiveWriteEntry.FromDirectory(source).Select(entry => entry.Path));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task AnEntryRefusedBeforeWritingLeavesTheWriterUsable(bool asynchronous) {
        using var fixture = new ArchiveFixtures();
        string path = Path.Combine(fixture.Root, "kept.tar");
        ArchiveWriteEntry refused = ArchiveWriteEntry.File("b.txt", () => throw new IOException("Nothing may be read."), compression: ArchiveCompression.Deflate);
        using (ArchiveWriter writer = ArchiveWriter.Create(path, ArchiveFormat.Tar)) {
            writer.Add(ArchiveWriteEntry.File("a.txt", new byte[] { 1 }));
            if (asynchronous) await Assert.ThrowsAsync<NotSupportedException>(() => writer.AddAsync(refused));
            else Assert.Throws<NotSupportedException>(() => writer.Add(refused));
        }
        using ArchiveReader reader = ArchiveReader.Open(path);
        Assert.Equal("a.txt", Assert.Single(reader.Entries).Path);
    }

    [Theory]
    [InlineData("zip")]
    [InlineData("tar")]
    [InlineData("tar.gz")]
    [InlineData("7z")]
    [InlineData("cab")]
    [InlineData("ar")]
    [InlineData("cpio")]
    [InlineData("iso")]
    public async Task CallerCodeThatThrowsDuringAnAddKeepsTheExistingArchive(string extension) {
        using var fixture = new ArchiveFixtures();
        string path = Path.Combine(fixture.Root, "kept." + extension);
        File.WriteAllText(path, "existing");
        ArchiveFormat format = extension == "ar" ? ArchiveFormat.Ar : ArchiveFormat.FromFileName(path)!.Value;
        foreach (string source in new[] { "progress", "open", "read", "close" }) {
            foreach (bool asynchronous in new[] { false, true }) {
                var options = new ArchiveWriterOptions();
                int reports = 0;
                if (source == "progress") options.Progress = new SynchronousProgress<OfficeProgress>(_ => { if (++reports == 2) throw new TimeZoneNotFoundException(); });
                ArchiveWriteEntry failing = source == "progress" ? ArchiveWriteEntry.File("b.txt", new byte[] { 2 })
                    : ArchiveWriteEntry.File("b.txt", () => source == "open" ? throw new TimeZoneNotFoundException() : new ThrowingContent(source));
                using (ArchiveWriter writer = ArchiveWriter.Create(path, format, options)) {
                    writer.Add(ArchiveWriteEntry.File("a.txt", new byte[] { 1 }));
                    if (asynchronous) await Assert.ThrowsAsync<TimeZoneNotFoundException>(() => writer.AddAsync(failing));
                    else Assert.Throws<TimeZoneNotFoundException>(() => writer.Add(failing));
                    Assert.Throws<InvalidOperationException>(() => writer.Complete());
                }
                Assert.Equal("existing", File.ReadAllText(path));
                Assert.Equal(new[] { path }, Directory.GetFiles(fixture.Root));
            }
        }
    }

    private sealed class ThrowingContent(string when) : MemoryStream(new byte[] { 2 }) {
        public override int Read(byte[] buffer, int offset, int count) => when == "read" ? throw new TimeZoneNotFoundException() : base.Read(buffer, offset, count);
        protected override void Dispose(bool disposing) {
            base.Dispose(disposing);
            if (when == "close" && disposing) throw new TimeZoneNotFoundException();
        }
    }

    [Fact]
    public void AHardLinkRefusedByZipStopsTheWriter() {
        using var fixture = new ArchiveFixtures();
        string path = Path.Combine(fixture.Root, "none.zip");
        using (ArchiveWriter writer = ArchiveWriter.Create(path, ArchiveFormat.Zip)) {
            writer.Add(ArchiveWriteEntry.File("a.txt", new byte[] { 1 }));
            Assert.Throws<NotSupportedException>(() => writer.Add(ArchiveWriteEntry.HardLink("b.txt", "a.txt")));
        }
        Assert.False(File.Exists(path));
    }

    [Fact]
    public void AProgressCallbackThatThrowsAfterPublishingKeepsTheArchive() {
        using var fixture = new ArchiveFixtures();
        string path = Path.Combine(fixture.Root, "kept.zip");
        var options = new ArchiveWriterOptions { Progress = new SynchronousProgress<OfficeProgress>(progress => {
            if (progress.Stage == OfficeProgressStage.Completed) throw new InvalidOperationException("The window is gone.");
        }) };
        using (ArchiveWriter writer = ArchiveWriter.Create(path, ArchiveFormat.Zip, options)) {
            writer.Add(ArchiveWriteEntry.File("a.txt", new byte[] { 1 }));
            Assert.Throws<InvalidOperationException>(() => writer.Complete());
        }
        using ArchiveReader reader = ArchiveReader.Open(path);
        Assert.Equal("a.txt", Assert.Single(reader.Entries).Path);
    }

    [Fact]
    public async Task AFailedAsynchronousAddStopsTheArchiveFromBeingFinishedOrPublished() {
        using var fixture = new ArchiveFixtures();
        string path = Path.Combine(fixture.Root, "failed.zip");
        ArchiveWriter writer = ArchiveWriter.Create(path, ArchiveFormat.Zip);
        await writer.AddAsync(ArchiveWriteEntry.File("kept.txt", new byte[] { 1 }));

        await Assert.ThrowsAsync<IOException>(() => writer.AddAsync(
            ArchiveWriteEntry.File("broken.txt", () => throw new IOException("The source is unavailable."))));

        await Assert.ThrowsAsync<InvalidOperationException>(() => writer.CompleteAsync());
        Assert.Throws<InvalidOperationException>(() => writer.Add(ArchiveWriteEntry.File("late.txt", new byte[] { 2 })));
        await writer.DisposeAsync();
        Assert.False(File.Exists(path));
    }
}

internal sealed class SynchronousProgress<T>(Action<T> report) : IProgress<T> {
    public void Report(T value) => report(value);
}
