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
}
