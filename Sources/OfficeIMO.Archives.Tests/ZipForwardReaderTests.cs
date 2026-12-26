using System.IO.Compression;

namespace OfficeIMO.Archives.Tests;

public sealed class ZipForwardReaderTests {
    private sealed record Member(string Path, long Length, ArchiveEntryKind Kind, DateTimeOffset? Time, string? Diagnostic, string Content);

    private static ArchiveReaderOptions Forward(string? password = null) => new() { ReadZipForward = true, Password = password };

    private static byte[] Pattern(int length, int seed) {
        var bytes = new byte[length];
        new Random(seed).NextBytes(bytes);
        return bytes;
    }

    private static List<Member> Read(byte[] archive, ArchiveReaderOptions options, out List<ArchiveStreamEntry> entries) {
        entries = new List<ArchiveStreamEntry>();
        var members = new List<Member>();
        using var source = new ZipArchiveWriterTests.NonSeekableStream(archive);
        foreach (ArchiveStreamEntry item in ArchiveReader.Enumerate(source, options)) {
            entries.Add(item);
            string content = "";
            if (item.Entry.Kind == ArchiveEntryKind.File && item.Entry.Diagnostic == null) {
                using Stream stream = item.OpenRead();
                using var copy = new MemoryStream();
                stream.CopyTo(copy);
                content = Convert.ToBase64String(copy.ToArray());
            }
            members.Add(new Member(item.Entry.RawName, item.Entry.Length, item.Entry.Kind, item.Entry.LastWriteTime, item.Entry.Diagnostic?.Code, content));
        }
        return members;
    }

    private static void Drain(byte[] archive, ArchiveReaderOptions? options = null) {
        foreach (ArchiveStreamEntry _ in ArchiveReader.Enumerate(new ZipArchiveWriterTests.NonSeekableStream(archive), options ?? Forward())) { }
    }

    private static byte[] Written(ZipArchiveWriterOptions options, params ArchiveWriteEntry[] entries) {
        using var output = new MemoryStream();
        options.LeaveOpen = true;
        using (ArchiveWriter writer = ArchiveWriter.Create(output, ArchiveFormat.Zip, options)) foreach (ArchiveWriteEntry entry in entries) writer.Add(entry);
        return output.ToArray();
    }

    /// <summary>What .NET writes when it cannot seek: Deflate members followed by data descriptors.</summary>
    private static byte[] Descriptors() {
        using var output = new ZipArchiveWriterTests.NonSeekableWriteStream();
        using (var zip = new ZipArchive(output, ZipArchiveMode.Create, leaveOpen: true)) {
            zip.CreateEntry("docs/");
            foreach (var (name, content) in new[] { ("docs/a.txt", Encoding.ASCII.GetBytes(new string('a', 5000))), ("noise.bin", Pattern(300_000, 1)), ("last.txt", new byte[] { 1 }) }) {
                using Stream stream = zip.CreateEntry(name).Open();
                stream.Write(content, 0, content.Length);
            }
        }
        return output.ToArray();
    }

    private static byte[] Archive(string kind) {
        ArchiveWriteEntry[] files = {
            ArchiveWriteEntry.Directory("docs"), ArchiveWriteEntry.File("docs/a.txt", Encoding.ASCII.GetBytes(new string('a', 5000))),
            ArchiveWriteEntry.File("empty", Array.Empty<byte>()), ArchiveWriteEntry.File("noise.bin", Pattern(200_000, 2)),
            ArchiveWriteEntry.File("zażółć.txt", new byte[] { 1, 2, 3 })
        };
        switch (kind) {
            case "descriptors": return Descriptors();
            case "aes": return Written(new ZipArchiveWriterOptions { Password = "secret" }, files);
            case "zipcrypto": return Written(new ZipArchiveWriterOptions { Password = "secret", Encryption = ZipEncryptionMethod.WeakZipCrypto }, files);
            default:
                var compression = kind switch {
                    "stored" => ArchiveCompression.Stored, "bzip2" => ArchiveCompression.BZip2, "zstandard" => ArchiveCompression.Zstandard,
                    "xz" => ArchiveCompression.Xz, _ => ArchiveCompression.Deflate
                };
                return Written(new ZipArchiveWriterOptions { Compression = compression }, files);
        }
    }

    [Theory]
    [InlineData("stored")]
    [InlineData("deflate")]
    [InlineData("bzip2")]
    [InlineData("zstandard")]
    [InlineData("xz")]
    [InlineData("aes")]
    [InlineData("zipcrypto")]
    [InlineData("descriptors")]
    public void AForwardReadReturnsWhatAStoredReadReturns(string kind) {
        byte[] archive = Archive(kind);

        List<Member> stored = Read(archive, new ArchiveReaderOptions { Password = "secret" }, out var storedEntries);
        List<Member> forward = Read(archive, Forward("secret"), out var entries);

        Assert.True(stored.Count >= 4);
        Assert.Equal(stored, forward);
        Assert.All(storedEntries, entry => Assert.False(entry.IsProvisional));
        Assert.All(entries, entry => Assert.False(entry.IsProvisional));
    }

    [Fact]
    public void AMemberIsAvailableBeforeTheRestArrivesAndStaysProvisionalUntilTheDirectoryIsChecked() {
        byte[] archive = Written(new ZipArchiveWriterOptions(), ArchiveWriteEntry.File("first.txt", new byte[] { 1, 2, 3 }), ArchiveWriteEntry.File("rest.bin", Pattern(500_000, 3)));
        using var source = new ZipArchiveWriterTests.NonSeekableStream(archive);

        using IEnumerator<ArchiveStreamEntry> members = ArchiveReader.Enumerate(source, Forward()).GetEnumerator();
        Assert.True(members.MoveNext());
        ArchiveStreamEntry first = members.Current;
        using (Stream content = first.OpenRead()) Assert.Equal(3, content.Length);
        Assert.True(source.Position < 1024, $"{source.Position} bytes were read for the first member.");
        Assert.True(members.MoveNext());
        Assert.True(first.IsProvisional);
        Assert.Throws<InvalidOperationException>(() => first.OpenRead());
        Assert.False(members.MoveNext());
        Assert.False(first.IsProvisional);
    }

    // Every case leaves the local headers as they were and changes what the directory says about them.
    [Theory]
    [InlineData("name")]
    [InlineData("checksum")]
    [InlineData("size")]
    [InlineData("method")]
    [InlineData("offset")]
    [InlineData("unlisted")]
    [InlineData("second-directory")]
    [InlineData("missing")]
    public void ADirectoryThatDisagreesWithTheMembersIsRefused(string change) {
        byte[] archive = ArchiveZipInspectionTests.Zip(("one.txt", "first"), ("two.txt", "other"));
        int directory = ArchiveZipInspectionTests.Central(archive), second = directory + 46 + 7, end = archive.Length - 22;
        switch (change) {
            case "name": archive[directory + 46] = (byte)'O'; break;
            case "checksum": archive[directory + 16] ^= 1; break;
            case "size": archive[directory + 20]++; archive[directory + 24]++; break;
            case "method": archive[directory + 10] ^= 8; break;
            case "offset": Array.Copy(archive, directory + 42, archive, second + 42, 4); break;
            case "unlisted":
                archive = archive.Take(directory).Concat(archive.Skip(second)).ToArray();
                ArchiveZipInspectionTests.Set16(archive, archive.Length - 14, 1);
                ArchiveZipInspectionTests.Set16(archive, archive.Length - 12, 1);
                BitConverter.GetBytes(end - second).CopyTo(archive, archive.Length - 10);
                break;
            case "second-directory":
                // The end record selects a copy whose first member has another name; the directory right after the members looks right.
                byte[] copy = archive.Skip(directory).ToArray();
                copy[46] = (byte)'O';
                archive = archive.Take(end).Concat(copy).ToArray();
                BitConverter.GetBytes(end).CopyTo(archive, archive.Length - 6);
                break;
            case "missing": archive = archive.Take(directory).ToArray(); break;
        }

        var seen = new List<ArchiveStreamEntry>();
        Assert.Throws<OfficeInvalidFileException>(() => {
            foreach (ArchiveStreamEntry item in ArchiveReader.Enumerate(new ZipArchiveWriterTests.NonSeekableStream(archive), Forward())) seen.Add(item);
        });
        Assert.Equal(2, seen.Count);
        Assert.All(seen, item => Assert.True(item.IsProvisional));
    }

    [Fact]
    public void AnEndRecordHiddenInTheLastMemberIsNotIgnored() {
        // A stored read follows the earliest end record whose comment reaches the end of the file, here one inside the member.
        byte[] archive = ArchiveZipInspectionTests.Zip(("one.txt", new string('x', 100)));
        int payload = ArchiveZipInspectionTests.Payload(archive);
        new byte[] { 0x50, 0x4b, 5, 6 }.CopyTo(archive, payload);
        Array.Clear(archive, payload + 4, 16);
        ArchiveZipInspectionTests.Set16(archive, payload + 20, (ushort)(archive.Length - payload - 22));

        Assert.Throws<OfficeInvalidFileException>(() => Read(archive, new ArchiveReaderOptions(), out _));
        Assert.Throws<OfficeInvalidFileException>(() => Drain(archive));
    }

    [Fact]
    public void ASymbolicLinkTheDirectoryRevealsIsRefusedAfterItWasReadAsAFile() {
        byte[] archive = Written(new ZipArchiveWriterOptions(), ArchiveWriteEntry.File("a.txt", new byte[] { 1 }), ArchiveWriteEntry.SymbolicLink("link", "a.txt"));

        var error = Assert.Throws<NotSupportedException>(() => Drain(archive));

        Assert.Contains("'link' is a symbolic link", error.Message);
    }

    [Theory]
    [InlineData(ArchiveCompression.Stored, null)]
    [InlineData(ArchiveCompression.BZip2, null)]
    [InlineData(ArchiveCompression.Deflate, "secret")]
    public void AMemberWithoutACertainEndIsRefused(ArchiveCompression compression, string? password) {
        byte[] archive = Written(new ZipArchiveWriterOptions { DataDescriptors = true, Compression = compression, Password = password },
            ArchiveWriteEntry.File("a.txt", Pattern(100, 4)));

        Assert.Single(Read(archive, new ArchiveReaderOptions { Password = password }, out _));
        var error = Assert.Throws<NotSupportedException>(() => Drain(archive, Forward(password)));
        Assert.Contains("ReadZipForward", error.Message);
    }

    [Fact]
    public void DataThatNoHeaderDescribesIsRefused() {
        byte[] archive = Descriptors();
        archive[ArchiveZipInspectionTests.Central(archive) - 1] ^= 1;
        Assert.Contains("descriptor", Assert.Throws<OfficeInvalidFileException>(() => Drain(archive)).Message);

        byte[] stored = ArchiveZipInspectionTests.Zip(("one.txt", "first"));
        int directory = ArchiveZipInspectionTests.Central(stored);
        Assert.Throws<NotSupportedException>(() => Drain(stored.Take(directory).Concat(new byte[4]).Concat(stored.Skip(directory)).ToArray()));
    }

    [Fact]
    public void DamagedContentIsNeverReturned() {
        byte[] archive = ArchiveZipInspectionTests.Zip(("one.txt", "first"));
        archive[ArchiveZipInspectionTests.Payload(archive)] ^= 1;
        using IEnumerator<ArchiveStreamEntry> members = ArchiveReader.Enumerate(new ZipArchiveWriterTests.NonSeekableStream(archive), Forward()).GetEnumerator();
        Assert.True(members.MoveNext());
        ArchiveStreamEntry item = members.Current;
        Assert.Throws<OfficeInvalidFileException>(() => item.OpenRead());
        members.Dispose();
        Assert.Throws<InvalidOperationException>(() => item.OpenRead());
        Assert.True(item.IsProvisional);
    }

    [Theory]
    [InlineData(nameof(ArchiveReaderOptions.MaxEntryCount))]
    [InlineData(nameof(ArchiveReaderOptions.MaxEntryBytes))]
    [InlineData(nameof(ArchiveReaderOptions.MaxExpandedBytes))]
    [InlineData(nameof(ArchiveReaderOptions.MaxDecompressionWorkBytes))]
    [InlineData(nameof(ArchiveReaderOptions.MaxInputBytes))]
    public void LimitsStopAForwardReadOfMembersWithoutDeclaredSizes(string limit) {
        ArchiveReaderOptions options = Forward();
        switch (limit) {
            case nameof(options.MaxEntryCount): options.MaxEntryCount = 2; break;
            case nameof(options.MaxEntryBytes): options.MaxEntryBytes = 200_000; break;
            case nameof(options.MaxExpandedBytes): options.MaxExpandedBytes = 302_000; break;
            case nameof(options.MaxDecompressionWorkBytes): options.MaxDecompressionWorkBytes = 100_000; break;
            default: options.MaxInputBytes = 100_000; break;
        }
        Assert.Equal(limit, Assert.Throws<OfficeLimitExceededException>(() => Drain(Descriptors(), options)).LimitName);
    }

    [Fact]
    public void TheSharedBudgetCountsAForwardReadOnce() {
        byte[] archive = Written(new ZipArchiveWriterOptions(), ArchiveWriteEntry.File("a.txt", new byte[1000]), ArchiveWriteEntry.File("b.txt", new byte[50]));
        var stored = new ArchiveOperationBudget();
        var forward = new ArchiveOperationBudget();

        Read(archive, new ArchiveReaderOptions { OperationBudget = stored }, out _);
        Read(archive, new ArchiveReaderOptions { OperationBudget = forward, ReadZipForward = true }, out _);

        Assert.Equal((stored.Usage.InputBytes, stored.Usage.EntryCount, stored.Usage.ExpandedBytes, stored.Usage.SelectedBytes),
            (forward.Usage.InputBytes, forward.Usage.EntryCount, forward.Usage.ExpandedBytes, forward.Usage.SelectedBytes));
    }

    [Fact]
    public void CancellationStopsWhileAMemberIsSkipped() {
        byte[] archive = Written(new ZipArchiveWriterOptions { Compression = ArchiveCompression.Stored }, ArchiveWriteEntry.File("large.bin", Pattern(2_000_000, 5)));
        using var cancellation = new CancellationTokenSource();
        using var source = new ZipArchiveWriterTests.NonSeekableStream(archive);
        using IEnumerator<ArchiveStreamEntry> members = ArchiveReader.Enumerate(source, Forward(), cancellation.Token).GetEnumerator();
        Assert.True(members.MoveNext());
        cancellation.Cancel();
        Assert.ThrowsAny<OperationCanceledException>(() => members.MoveNext());
        Assert.True(source.Position < 1024);
    }

    [Fact]
    public void AMemberAboveTheMemoryBoundGoesThroughATemporaryFile() {
        byte[] large = Pattern(9 * 1024 * 1024, 6);
        byte[] archive = Written(new ZipArchiveWriterOptions(), ArchiveWriteEntry.File("large.bin", large), ArchiveWriteEntry.File("small", new byte[] { 7 }));
        List<Member> members = Read(archive, Forward(), out _);
        Assert.Equal(Convert.ToBase64String(large), members[0].Content);
        Assert.Equal("Bw==", members[1].Content);
    }

    /// <summary>Changes single bytes of small archives. Whatever the change does, a forward read that reaches the end must have
    /// returned what a stored read returns.</summary>
    [Theory]
    [InlineData("deflate")]
    [InlineData("descriptors")]
    public void AFinishedForwardReadNeverDisagreesWithAStoredRead(string kind) {
        byte[] original;
        using (var output = kind == "descriptors" ? new ZipArchiveWriterTests.NonSeekableWriteStream() : new MemoryStream()) {
            using (var zip = new ZipArchive(output, ZipArchiveMode.Create, leaveOpen: true))
                foreach (string name in new[] { "a.txt", "b/", "c.txt" }) {
                    using Stream stream = zip.CreateEntry(name).Open();
                    if (name != "b/") stream.Write(Encoding.ASCII.GetBytes("content of " + name), 0, 16);
                }
            original = output.ToArray();
        }
        int finished = 0;
        foreach (int index in Enumerable.Range(0, original.Length))
            foreach (byte value in new byte[] { 0, 1, 8, 0xff, (byte)(original[index] ^ 1), (byte)(original[index] ^ 0x80) }) {
                byte[] archive = (byte[])original.Clone();
                archive[index] = value;
                List<Member> forward;
                try { forward = Read(archive, Forward(), out _); }
                catch (Exception error) when (error is OfficeInvalidFileException or NotSupportedException or OfficeLimitExceededException or OfficePasswordException) { continue; }
                finished++;
                List<Member> stored = Read(archive, new ArchiveReaderOptions(), out _);
                // The time comes from the local header, and a stored read takes it from the directory.
                Assert.Equal(stored.Select(member => member with { Time = null }), forward.Select(member => member with { Time = null }));
            }
        Assert.True(finished > 20, $"Only {finished} changed archives were read to the end.");
    }

    [Fact]
    public void TheRatioCoversTheWholeArchiveAsInAStoredRead() {
        // The first member alone exceeds the ratio, and the input after it makes up for that.
        byte[] archive = Written(new ZipArchiveWriterOptions(), ArchiveWriteEntry.File("zeros", new byte[400_000]), ArchiveWriteEntry.File("noise", Pattern(300_000, 7)));
        List<Member> stored = Read(archive, new ArchiveReaderOptions { MaxCompressionRatio = 3 }, out _);
        ArchiveReaderOptions options = Forward();
        options.MaxCompressionRatio = 3;
        Assert.Equal(stored, Read(archive, options, out _));

        // Within this input limit nothing could make up for it, so the rest isn't read.
        options.MaxInputBytes = 100_000;
        using var source = new ZipArchiveWriterTests.NonSeekableStream(archive);
        using IEnumerator<ArchiveStreamEntry> members = ArchiveReader.Enumerate(source, options).GetEnumerator();
        Assert.True(members.MoveNext());
        Assert.Equal("Operation.MaxCompressionRatio", Assert.Throws<OfficeLimitExceededException>(() => members.Current.OpenRead()).LimitName);
        Assert.True(source.Position < 5000, $"{source.Position} bytes were read.");
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void EmptyBlocksStopAtTheWorkLimit(bool shared) {
        // A million bytes of empty stored blocks, then the last block. They decode to nothing.
        byte[] archive = Generated(new Random(8), Enumerable.Range(0, 200_000).SelectMany(_ => new byte[] { 0, 0, 0, 0xff, 0xff }).Concat(new byte[] { 3, 0 }).ToArray());
        ArchiveReaderOptions options = Forward();
        if (shared) options.OperationBudget = new ArchiveOperationBudget(new ArchiveOperationLimits { MaxDecompressionWorkBytes = 10_000 });
        else options.MaxDecompressionWorkBytes = 10_000;
        using var source = new ZipArchiveWriterTests.NonSeekableStream(archive);
        var error = Assert.Throws<OfficeLimitExceededException>(() => ArchiveReader.Enumerate(source, options).First());
        Assert.Equal(shared ? "Operation.MaxDecompressionWorkBytes" : "MaxDecompressionWorkBytes", error.LimitName);
        Assert.InRange(source.Position, 9_000, 11_000);
    }

    [Fact]
    public void WorkCountsCompressedAndDecodedBytesTogether() {
        byte[] content = Pattern(300_000, 9);
        using var packed = new MemoryStream();
        using (var deflate = new DeflateStream(packed, CompressionLevel.Optimal, leaveOpen: true)) deflate.Write(content, 0, content.Length);
        var random = new Random(10);
        foreach (byte[] payload in new[] { packed.ToArray(), Deflated(content, random), Deflated(new byte[300_000], random), new byte[] { 3, 0 } }) {
            Assert.True(Measure(long.MaxValue, out long consumed, out long output, out _));
            long need = consumed + output;
            Assert.True(Measure(need, out _, out _, out bool exceeded));
            Assert.False(exceeded);
            Assert.False(Measure(need - 1, out _, out _, out exceeded));
            Assert.True(exceeded);
            Assert.False(Measure(need / 2, out consumed, out output, out exceeded));
            Assert.True(exceeded);
            // It stops within one stored block of the limit.
            Assert.True(consumed + output <= need / 2 + 2 * ushort.MaxValue, $"{consumed} + {output} of {need / 2}");

            bool Measure(long work, out long taken, out long decoded, out bool tooMuch) =>
                OfficeIMO.Core.Internal.OfficeDeflateStreamValidator.TryMeasure(new MemoryStream(payload.Concat(new byte[100]).ToArray()), long.MaxValue, long.MaxValue, work, out taken, out decoded, out _, out tooMuch);
        }
    }

    [Fact]
    public void EveryWorkLimitBelowTheNeedIsReportedAsThatLimit() {
        // Empty and filled stored blocks, a fixed block and an empty last one, so the limit falls inside each kind of header.
        byte[] stored = { 0, 0, 0, 0xff, 0xff, 0, 3, 0, 0xfc, 0xff, 1, 2, 3 };
        foreach (byte[] payload in new[] { stored.Concat(stored).Concat(new byte[] { 3, 0 }).ToArray(), Deflated(Pattern(400, 12), new Random(13)), Deflated(new byte[400], new Random(14)) }) {
            Assert.True(OfficeIMO.Core.Internal.OfficeDeflateStreamValidator.TryMeasure(new MemoryStream(payload), long.MaxValue, long.MaxValue, out long consumed, out long output, out _));
            for (long work = 0; work < consumed + output; work++) {
                Assert.False(OfficeIMO.Core.Internal.OfficeDeflateStreamValidator.TryMeasure(new MemoryStream(payload), long.MaxValue, long.MaxValue, work, out _, out _, out bool tooLong, out bool tooMuchWork));
                Assert.True(tooMuchWork && !tooLong, $"Work {work} of {consumed + output}");
            }
        }
    }

    /// <summary>Reads the same refused archive again and again under one shared budget. Each case says how much work one read does.</summary>
    [Theory]
    [InlineData("own work limit", 5_980, 6_000)]
    [InlineData("shared work limit", 49_980, 50_000)]
    [InlineData("entry limit", 12_000, 12_020)]
    [InlineData("output limit", 12_000, 12_020)]
    [InlineData("damaged", 12_001, 12_001)]
    [InlineData("truncated", 12_000, 12_000)]
    [InlineData("cancelled", 4_000, 12_002)]
    [InlineData("failing source", 4_000, 12_002)]
    public void ARefusedMemberCountsTheWorkItTook(string cause, long least, long most) {
        const int limit = 50_000;
        byte[] Empty(int blocks) => Enumerable.Range(0, blocks).SelectMany(_ => new byte[] { 0, 0, 0, 0xff, 0xff }).ToArray();
        byte[] payload = Empty(cause == "shared work limit" ? 20_000 : 2_400).Concat(cause switch {
            "damaged" => new byte[] { 7 },
            "entry limit" or "output limit" => new byte[] { 0, 4, 0, 0xfb, 0xff, 1, 2, 3, 4 },
            _ => new byte[] { 3, 0 }
        }).ToArray();
        byte[] archive = Generated(new Random(8), payload);
        int header = 30 + ArchiveLittleEndianAt(archive, 26) + ArchiveLittleEndianAt(archive, 28);
        if (cause == "truncated") Array.Resize(ref archive, header + 12_000);
        var budget = new ArchiveOperationBudget(new ArchiveOperationLimits { MaxDecompressionWorkBytes = limit });
        long taken = 0;
        for (int round = 0; round < 20; round++) {
            using var cancellation = new CancellationTokenSource();
            ArchiveReaderOptions options = Forward();
            options.OperationBudget = budget;
            if (cause == "own work limit") options.MaxDecompressionWorkBytes = 6_000;
            if (cause == "entry limit") options.MaxEntryBytes = 3;
            if (cause == "output limit") options.MaxExpandedBytes = 3;
            using var source = new InterruptedStream(archive, header + 4_096, cause switch {
                "cancelled" => cancellation.Cancel,
                "failing source" => () => throw new IOException("The source failed."),
                _ => null
            });
            long before = budget.Usage.DecompressionWorkBytes, remaining = limit - before;
            Exception error = Assert.ThrowsAny<Exception>(() => ArchiveReader.Enumerate(source, options, cancellation.Token).First());
            long work = budget.Usage.DecompressionWorkBytes - before;
            if (remaining > most) {
                Assert.InRange(work, least, most);
                Assert.IsType(cause switch {
                    "damaged" or "truncated" => typeof(OfficeInvalidFileException),
                    "cancelled" => typeof(OperationCanceledException),
                    "failing source" => typeof(IOException),
                    _ => typeof(OfficeLimitExceededException)
                }, error);
            }
            // Empty blocks decode to nothing, so the content that was read is the work. The first 512 bytes are always read, to
            // recognize the format.
            if (source.Position > 512) taken += Math.Min(source.Position - header, payload.Length);
            if (cause is not ("cancelled" or "failing source")) Assert.True(taken <= limit, $"{taken} bytes were read in {round + 1} rounds.");
        }
        Assert.InRange(budget.Usage.DecompressionWorkBytes, limit - 20, limit);
    }

    private static int ArchiveLittleEndianAt(byte[] bytes, int offset) => bytes[offset] | bytes[offset + 1] << 8;

    [Theory]
    [InlineData(0, 15, true)]
    [InlineData(50, 15, true)]
    [InlineData(50, 65, true)]
    [InlineData(200, 15, false)]
    [InlineData(200, 215, false)]
    public void AStoredBlockThatIsCutOffIsDamagedAtAnyWorkLimit(int present, long work, bool isDamaged) {
        // A gzip header and a last stored block of 200 bytes. The rest of the file is missing.
        byte[] file = new byte[] { 0x1f, 0x8b, 8, 0, 0, 0, 0, 0, 0, 0xff, 1, 200, 0, 0x37, 0xff }.Concat(new byte[present]).ToArray();
        var options = new ArchiveDecompressionOptions { MaxDecompressionWorkBytes = work };
        Exception error = Assert.ThrowsAny<Exception>(() => ArchiveCodec.Decompress(new MemoryStream(file), new MemoryStream(), options));
        Assert.IsType(isDamaged ? typeof(OfficeInvalidFileException) : typeof(OfficeLimitExceededException), error);
    }

    /// <summary>Does something once when a read starts at or after a position.</summary>
    private sealed class InterruptedStream(byte[] bytes, long position, Action? interrupt) : MemoryStream(bytes, writable: false) {
        public override bool CanSeek => false;
        public override int Read(byte[] buffer, int offset, int count) {
            if (Position >= position) interrupt?.Invoke();
            return base.Read(buffer, offset, count);
        }
    }

    [Theory]
    [InlineData(new byte[] { 7, 0 }, 1)] // a block type that doesn't exist
    [InlineData(new byte[] { 0, 0, 0, 0xff, 0xff, 7, 0 }, 6)]
    [InlineData(new byte[] { 0, 1, 0, 0, 0, 1 }, 5)] // a length that disagrees with its complement
    [InlineData(new byte[] { 3, 2, 0 }, 2)] // a match before any content
    public void DamageRightAtTheWorkLimitIsReportedAsDamage(byte[] payload, long work) {
        Assert.False(OfficeIMO.Core.Internal.OfficeDeflateStreamValidator.TryMeasure(new MemoryStream(payload), long.MaxValue, long.MaxValue, work,
            out long consumed, out _, out bool tooLong, out bool tooMuchWork));
        Assert.False(tooLong || tooMuchWork);
        Assert.Equal(work, consumed);
        ArchiveReaderOptions options = Forward();
        options.MaxDecompressionWorkBytes = work;
        Assert.Throws<OfficeInvalidFileException>(() => ArchiveReader.Enumerate(new MemoryStream(Generated(new Random(8), payload)), options).First());
    }

    [Theory]
    [InlineData("own work")]
    [InlineData("shared work")]
    [InlineData("shared output")]
    [InlineData("shared selection")]
    [InlineData("ratio")]
    public void AMemberThatALimitRefusesIsNotRead(string limit) {
        byte[] archive = Written(new ZipArchiveWriterOptions { Compression = ArchiveCompression.Stored }, ArchiveWriteEntry.File("large.bin", Pattern(9_000_000, 11)));
        ArchiveReaderOptions options = Forward();
        switch (limit) {
            case "own work": options.MaxDecompressionWorkBytes = 1; break;
            case "shared work": options.OperationBudget = new ArchiveOperationBudget(new ArchiveOperationLimits { MaxDecompressionWorkBytes = 1 }); break;
            case "shared output": options.OperationBudget = new ArchiveOperationBudget(new ArchiveOperationLimits { MaxExpandedBytes = 1 }); break;
            case "shared selection": options.OperationBudget = new ArchiveOperationBudget(new ArchiveOperationLimits { MaxSelectedBytes = 1 }); break;
            // Even all the input that is allowed would be too little.
            default: options.MaxCompressionRatio = 0.5; options.MaxInputBytes = 10_000_000; break;
        }
        using var source = new ZipArchiveWriterTests.NonSeekableStream(archive);
        using IEnumerator<ArchiveStreamEntry> members = ArchiveReader.Enumerate(source, options).GetEnumerator();
        Assert.True(members.MoveNext());
        Assert.Throws<OfficeLimitExceededException>(() => members.Current.OpenRead());
        Assert.True(source.Position < 1024, $"{source.Position} bytes were read.");
    }

    /// <summary>Finds what each generated archive needs under one limit, then reads it both ways just below, at and above that.</summary>
    [Theory]
    [InlineData("ratio")]
    [InlineData("work")]
    [InlineData("shared work")]
    [InlineData("shared output")]
    [InlineData("entry")]
    [InlineData("output")]
    [InlineData("input")]
    public void LimitsAcceptAndRefuseTheSameBothWays(string limit) {
        var random = new Random(limit.Length);
        for (int round = 0; round < 40; round++) {
            byte[] archive = Generated(random);
            int skip = random.Next(3), chunk = random.Next(2) == 0 ? random.Next(100, 3000) : int.MaxValue;
            var used = new ArchiveOperationBudget[] { new(), new() };
            var lengths = new List<long>();
            string complete = "";
            foreach (bool forward in new[] { false, true }) {
                complete = Outcome(archive, new ArchiveReaderOptions { ReadZipForward = forward, OperationBudget = used[forward ? 1 : 0] }, skip, chunk, countsMembers: false);
                Assert.StartsWith("file0:", complete);
            }
            foreach (ArchiveStreamEntry item in ArchiveReader.Enumerate(new MemoryStream(archive))) lengths.Add(item.Entry.Length);
            foreach (int difference in new[] { -1, 0, 1 }) {
                var outcomes = new List<string>();
                foreach (bool forward in new[] { false, true }) {
                    // Finding the end of a member with a data descriptor is work that a stored read doesn't have.
                    ArchiveResourceUsage usage = used[forward ? 1 : 0].Usage;
                    var options = new ArchiveReaderOptions { ReadZipForward = forward };
                    switch (limit) {
                        case "ratio":
                            if (usage.ExpandedBytes == 0) continue;
                            options.MaxCompressionRatio = (double)usage.ExpandedBytes / usage.InputBytes * (1 + difference * 1e-9);
                            break;
                        case "work":
                            if (used.Min(each => each.Usage.DecompressionWorkBytes) + difference < 1) continue;
                            options.MaxDecompressionWorkBytes = usage.DecompressionWorkBytes + difference;
                            break;
                        case "shared work":
                            if (used.Min(each => each.Usage.DecompressionWorkBytes) + difference < 0) continue;
                            options.OperationBudget = new ArchiveOperationBudget(new ArchiveOperationLimits { MaxDecompressionWorkBytes = usage.DecompressionWorkBytes + difference });
                            break;
                        case "shared output":
                            if (usage.ExpandedBytes + difference < 0) continue;
                            options.OperationBudget = new ArchiveOperationBudget(new ArchiveOperationLimits { MaxExpandedBytes = usage.ExpandedBytes + difference });
                            break;
                        case "entry":
                            if (lengths.Max() + difference < 1) continue;
                            options.MaxEntryBytes = lengths.Max() + difference;
                            break;
                        case "output":
                            if (lengths.Sum() + difference < 1) continue;
                            options.MaxExpandedBytes = lengths.Sum() + difference;
                            break;
                        default: options.MaxInputBytes = archive.Length + difference; break;
                    }
                    outcomes.Add(Outcome(archive, options, skip, chunk, countsMembers: false));
                }
                if (outcomes.Count == 0) continue;
                Assert.True(outcomes.Count == 2 && outcomes[0] == outcomes[1], $"Round {round}, {limit} {difference:+0;-0;0}: {string.Join(" / ", outcomes)}");
                Assert.True(outcomes[0] == complete == difference >= 0, $"Round {round}, {limit} {difference:+0;-0;0}: {outcomes[0]}");
            }
        }
    }

    /// <summary>Reads generated archives both ways: every kind of Deflate block, all layouts of sizes and descriptors, lengths around the
    /// buffers, and one limit at a time.</summary>
    [Theory]
    [InlineData(1)]
    [InlineData(2)]
    [InlineData(3)]
    [InlineData(4)]
    public void GeneratedArchivesReadTheSameBothWays(int seed) {
        var random = new Random(seed);
        int complete = 0, limited = 0;
        for (int round = 0; round < 150; round++) {
            byte[] archive = Generated(random);
            int limit = random.Next(6), skip = random.Next(4), chunk = random.Next(3) == 0 ? random.Next(1, 3000) : int.MaxValue;
            double ratio = new[] { 0.9, 1, 1.5, 3, 20 }[random.Next(5)];
            int bytes = random.Next(1, 150_000);
            ArchiveReaderOptions Options(bool forward) {
                var options = new ArchiveReaderOptions { ReadZipForward = forward };
                switch (limit) {
                    case 0: case 1: options.MaxCompressionRatio = ratio; break;
                    case 2: options.MaxEntryBytes = bytes; break;
                    case 3: options.MaxExpandedBytes = bytes; break;
                    case 4: options.MaxInputBytes = archive.Length - bytes % 2; break;
                }
                return options;
            }
            string stored = Outcome(archive, Options(false), skip, chunk, countsMembers: limit < 2), forward = Outcome(archive, Options(true), skip, chunk, countsMembers: limit < 2);
            Assert.True(stored == forward, $"Seed {seed}, round {round}, limit {limit}: stored {stored}, forward {forward}");
            if (stored.StartsWith("limit", StringComparison.Ordinal)) limited++; else complete++;

            byte[] cut = archive.Take(random.Next(4, archive.Length)).ToArray();
            string shortened = Outcome(cut, Forward(), skip, chunk, countsMembers: false);
            Assert.True(shortened == "invalid", $"Seed {seed}, round {round}, cut to {cut.Length} of {archive.Length}: {shortened}");
        }
        Assert.True(complete > 30 && limited > 30, $"{complete} archives were read and {limited} exceeded a limit.");
    }

    private static string Outcome(byte[] archive, ArchiveReaderOptions options, int skip, int chunk, bool countsMembers) {
        var read = new StringBuilder();
        int members = 0;
        try {
            foreach (ArchiveStreamEntry item in ArchiveReader.Enumerate(new ChunkedStream(archive, chunk), options)) {
                read.Append(item.Entry.RawName).Append(':').Append(item.Entry.Length);
                if (skip == 0 || members % (skip + 1) != 0) {
                    using Stream content = item.OpenRead();
                    using var copy = new MemoryStream();
                    content.CopyTo(copy);
                    read.Append(':').Append(copy.Length).Append(':').Append(OfficeIMO.Drawing.OfficeCrc32.Compute(copy.ToArray(), 0, (int)copy.Length));
                }
                read.Append(' ');
                members++;
            }
            return read.ToString();
        } catch (OfficeLimitExceededException error) {
            return "limit " + error.LimitName + (countsMembers ? " after " + members : "");
        } catch (OfficeInvalidFileException) {
            return "invalid";
        }
    }

    /// <summary>Gives back at most so many bytes at a time, like a network.</summary>
    private sealed class ChunkedStream(byte[] bytes, int chunk) : MemoryStream(bytes, writable: false) {
        public override bool CanSeek => false;
        public override int Read(byte[] buffer, int offset, int count) => base.Read(buffer, offset, Math.Min(count, chunk));
    }

    private static readonly int[] Lengths = { 0, 1, 460, 512, 4096, 8192, 12288, 32768, 65535, 81920, 100_000 };

    /// <param name="random">Chooses everything that isn't given.</param>
    /// <param name="only">The Deflate data of a single empty member with a data descriptor.</param>
    private static byte[] Generated(Random random, byte[]? only = null) {
        using var archive = new MemoryStream();
        using var directory = new MemoryStream();
        var output = new BinaryWriter(archive);
        var central = new BinaryWriter(directory);
        int count = only != null ? 1 : random.Next(1, 5);
        for (int index = 0; index < count; index++) {
            var content = new byte[only != null ? 0 : Math.Max(0, Lengths[random.Next(Lengths.Length)] + random.Next(-60, 4))];
            if (random.Next(2) == 0) random.NextBytes(content);
            bool deflated = random.Next(4) != 0, wide = random.Next(3) == 0, descriptor = deflated && random.Next(3) != 0, signed = random.Next(2) == 0;
            if (only != null) deflated = descriptor = true;
            byte[] payload = only ?? (deflated ? Deflated(content, random) : content), name = Encoding.ASCII.GetBytes("file" + index);
            uint checksum = OfficeIMO.Drawing.OfficeCrc32.Compute(content, 0, content.Length), offset = (uint)archive.Position;
            Header(output, false, descriptor ? 0 : checksum, descriptor ? 0 : payload.Length, descriptor ? 0 : content.Length);
            output.Write(payload);
            if (descriptor) {
                if (signed) output.Write(0x08074b50);
                output.Write(checksum);
                if (wide) { output.Write((long)payload.Length); output.Write((long)content.Length); }
                else { output.Write(payload.Length); output.Write(content.Length); }
            }
            Header(central, true, checksum, payload.Length, content.Length);

            void Header(BinaryWriter writer, bool isCentral, uint crc, int packed, int plain) {
                writer.Write(isCentral ? 0x02014b50 : 0x04034b50);
                if (isCentral) writer.Write((ushort)45);
                foreach (int value in new[] { 45, descriptor ? 8 : 0, deflated ? 8 : 0, 0, 0x21 }) writer.Write((ushort)value);
                writer.Write(crc);
                writer.Write(wide ? -1 : packed);
                writer.Write(wide ? -1 : plain);
                writer.Write((ushort)name.Length);
                writer.Write((ushort)(wide ? 20 : 0));
                if (isCentral) {
                    writer.Write(new byte[10]);
                    writer.Write(offset);
                }
                writer.Write(name);
                if (!wide) return;
                writer.Write((ushort)1);
                writer.Write((ushort)16);
                writer.Write((long)plain);
                writer.Write((long)packed);
            }
        }
        uint start = (uint)archive.Position;
        output.Write(directory.ToArray());
        output.Write(0x06054b50);
        output.Write(0);
        output.Write((ushort)count);
        output.Write((ushort)count);
        output.Write((uint)directory.Length);
        output.Write(start);
        output.Write((ushort)0);
        return archive.ToArray();
    }

    /// <summary>Stored blocks and blocks with the fixed code in any order, and in half of the cases what .NET compresses at the end.</summary>
    private static byte[] Deflated(byte[] content, Random random) {
        var output = new List<byte>();
        int bits = 0, used = 0, position = 0;
        bool compressed = random.Next(2) == 0;
        void Put(int value, int count) {
            for (int bit = 0; bit < count; bit++) {
                bits |= (value >> bit & 1) << used;
                if (++used == 8) Flush();
            }
        }
        void Flush() {
            if (used > 0) output.Add((byte)bits);
            bits = used = 0;
        }
        void Code(int value, int count) {
            // Codes start with their highest bit.
            for (int bit = count - 1; bit >= 0; bit--) Put(value >> bit & 1, 1);
        }
        void Stored(int length, bool last) {
            Put(last ? 1 : 0, 3);
            Flush();
            Put(length, 16);
            Put(~length, 16);
            for (int index = 0; index < length; index++) output.Add(content[position++]);
        }
        int own = compressed ? random.Next(content.Length + 1) : content.Length;
        bool ended = false;
        while (position < own || !ended && !compressed) {
            int length = Math.Min(own - position, random.Next(3) == 0 ? random.Next(1, 5000) : ushort.MaxValue);
            ended = !compressed && position + length == own;
            if (random.Next(2) == 0) Stored(length, ended);
            else {
                Put(ended ? 3 : 2, 3);
                for (int end = position + length; position < end; position++) {
                    if (content[position] < 144) Code(0x30 + content[position], 8);
                    else Code(0x190 + content[position] - 144, 9);
                }
                Code(0, 7);
            }
        }
        if (!compressed) {
            Flush();
            return output.ToArray();
        }
        // An empty stored block ends at a whole byte.
        Stored(0, last: false);
        using var rest = new MemoryStream();
        using (var deflate = new DeflateStream(rest, CompressionLevel.Optimal, leaveOpen: true)) deflate.Write(content, own, content.Length - own);
        // .NET Framework writes nothing for empty content; this is an empty last block.
        return output.Concat(rest.Length > 0 ? rest.ToArray() : new byte[] { 3, 0 }).ToArray();
    }
}
