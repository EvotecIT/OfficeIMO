using System.Text;
using OfficeIMO.Archives;

namespace OfficeIMO.Fuzzing;

/// <summary>Archive packages, single codecs, reading in one pass, volumes, repair, extraction and what the writers produce.</summary>
internal static class ArchiveTargets {
    private const string Password = "secret";

    public static IReadOnlyList<FuzzTarget> All { get; } = [
        new("msi", "ArchiveReader.ReadMsiPackageInfo and Open on Windows Installer packages, then every member", [".msi"], ReadMsi, ArchiveSeeds.Msi),
        new("rpm", "ArchiveReader.ReadLinuxPackageInfo and Open on RPM packages, then every member", [".rpm"], ReadLinuxPackage, ArchiveSeeds.Rpm),
        new("deb", "ArchiveReader.ReadLinuxPackageInfo and Open on Debian packages, as an archive and as the installed files", [".deb"], ReadLinuxPackage, ArchiveSeeds.Deb),
        new("xar", "ArchiveReader.Open on a table of contents that is wrapped into a XAR archive, and on installer packages as the installed files", [], ReadXar, ArchiveSeeds.Xar),
        new("lzma", "ArchiveCodec.Decompress for LZMA-alone files", [".lzma"], bytes => Decompress(bytes, ArchiveCompression.Lzma)),
        new("brotli", "ArchiveCodec.Decompress for Brotli", [".br"], bytes => Decompress(bytes, ArchiveCompression.Brotli)),
        new("unix-compress", "ArchiveCodec.Decompress for .Z files", [".z"], bytes => Decompress(bytes, ArchiveCompression.UnixCompress), MaxSeedBytes: 64 * 1024),
        new("zstd-dictionary", "ZstandardDictionary.Load, then compressing with the dictionary and reading it back", [".dict"], UseDictionary, ArchiveSeeds.ZstandardDictionaries),
        new("compressed-tar", "ArchiveReader.Open on compressed tar archives, then every member", [], bytes => ReadMembers(bytes), ArchiveSeeds.CompressedTar),
        new("archive-stream", "ArchiveReader.Enumerate on a stream that cannot seek, for ZIP, tar and the other containers", [".zip", ".tar", ".cpio", ".ar"], EnumerateForward,
            MaxSeedBytes: 64 * 1024, RepairChecksums: Checksums.Repair),
        new("archive-volumes", "ArchiveReader.Open on the volumes of RAR, ZIP, 7z and CAB sets", [], ReadVolumes, ArchiveSeeds.Volumes, RepairChecksums: RepairVolumes),
        new("archive-recovery", "ArchiveRecovery.Recover on damaged ZIP and tar archives, then reading the result", [".zip", ".tar"], Recover,
            MaxSeedBytes: 64 * 1024, RepairChecksums: Checksums.Repair),
        new("archive-extract", "ArchiveReader.Extract into a folder, checking that nothing lands outside it", [".zip", ".tar", ".cpio"], Extract, ArchiveSeeds.Links,
            MaxSeedBytes: 32 * 1024, RepairChecksums: Checksums.Repair),
        new("archive-writers", "ArchiveWriter for every format on generated members, then reading them back", [], WriteAndRead, ArchiveSeeds.Content),
        new("codec-writers", "ArchiveCodec.Compress for every method and level, then reading it back", [], CompressAndRead, ArchiveSeeds.Content),
    ];

    private static void ReadMembers(byte[] bytes, ArchiveReaderOptions? options = null) {
        using ArchiveReader reader = ArchiveReader.Open(new MemoryStream(bytes), options);
        ReadMembers(reader);
    }

    private static void ReadMembers(ArchiveReader reader) {
        for (int ordinal = 0; ordinal < reader.Entries.Count && ordinal < 64; ordinal++) {
            if (reader.Entries[ordinal] is { IsDirectory: true } or { Diagnostic: not null }) continue;
            using Stream member = reader.OpenRead(ordinal);
            member.CopyTo(Stream.Null);
        }
    }

    // Each step runs even when an earlier one refuses the input, because they read different parts of it.
    internal static void EachStep(params Action[] steps) {
        Exception? refusal = null;
        int accepted = 0;
        foreach (Action step in steps) {
            try {
                step();
                accepted++;
            } catch (Exception exception) when (ContractExceptions.IsExpected(exception)) {
                refusal = exception;
            }
        }
        if (accepted == 0 && refusal is not null) throw new InvalidDataException("Every step refused the input.", refusal);
    }

    private static void ReadMsi(byte[] bytes) => EachStep(
        () => _ = ArchiveReader.ReadMsiPackageInfo(new MemoryStream(bytes)).CustomActions.Count,
        () => ReadMembers(bytes));

    private static void ReadLinuxPackage(byte[] bytes) => EachStep(
        () => _ = ArchiveReader.ReadLinuxPackageInfo(new MemoryStream(bytes)).Name,
        () => ReadMembers(bytes),
        () => ReadMembers(bytes, new ArchiveReaderOptions { OpenPackagesAsInstalledFiles = true }));

    // The table of contents of a XAR archive is compressed and signed, so only a wrapped one reaches its reader.
    private static void ReadXar(byte[] bytes) {
        byte[] archive = bytes.AsSpan().StartsWith("xar!"u8) ? bytes
            : new OfficeIMO.Archives.Tests.XarBuilder { Prolog = string.Empty }.File("a.txt", "content"u8.ToArray()).Raw(Encoding.UTF8.GetString(bytes)).Build();
        EachStep(
            () => ReadMembers(archive),
            () => ReadMembers(archive, new ArchiveReaderOptions { OpenPackagesAsInstalledFiles = true }));
    }

    private static void Decompress(byte[] bytes, ArchiveCompression method) =>
        ArchiveCodec.Decompress(new MemoryStream(bytes), Stream.Null, new ArchiveDecompressionOptions { Method = method });

    private static readonly byte[] Sample = Encoding.UTF8.GetBytes(string.Concat(Enumerable.Range(0, 200).Select(static index => "record " + index % 7 + " value " + index + "\n")));

    private static void UseDictionary(byte[] bytes) => EachStep(
        () => UseDictionary(ZstandardDictionary.Load(bytes)),
        () => UseDictionary(ZstandardDictionary.LoadRaw(bytes)));

    private static void UseDictionary(ZstandardDictionary dictionary) {
        var packed = new MemoryStream();
        ArchiveCodec.Compress(new MemoryStream(Sample), packed, ArchiveCompression.Zstandard, new ArchiveCompressionOptions { ZstandardDictionary = dictionary });
        Written("Zstandard with a dictionary", () => {
            var unpacked = new MemoryStream();
            ArchiveCodec.Decompress(new MemoryStream(packed.ToArray()), unpacked, new ArchiveDecompressionOptions { Method = ArchiveCompression.Zstandard, ZstandardDictionary = dictionary });
            Same(Sample, unpacked.ToArray(), "Zstandard with a dictionary");
        });
    }

    private static void EnumerateForward(byte[] bytes) => EachStep(
        () => EnumerateForward(bytes, new ArchiveReaderOptions { Password = Password }),
        () => EnumerateForward(bytes, new ArchiveReaderOptions { Password = Password, ReadZipForward = true }));

    private static void EnumerateForward(byte[] bytes, ArchiveReaderOptions options) {
        int read = 0;
        foreach (ArchiveStreamEntry entry in ArchiveReader.Enumerate(new ForwardStream(bytes), options)) {
            // Every third member is left unread, because skipping is a path of its own.
            if (entry.Entry is { IsDirectory: false, CanRead: true, LinkTarget: null } && read % 3 != 2) {
                using Stream member = entry.OpenRead();
                member.CopyTo(Stream.Null);
            }
            if (++read == 64) break;
        }
    }

    private static void ReadVolumes(byte[] bytes) {
        Stream[] volumes = FolderInput.Unpack(bytes).OrderBy(static file => file.Name, StringComparer.Ordinal)
            .Select(static file => (Stream)new MemoryStream(file.Data)).ToArray();
        // No volumes at all is a mistake of the caller.
        if (volumes.Length == 0) throw new InvalidDataException("The input holds no volumes.");
        using ArchiveReader reader = ArchiveReader.Open(volumes, new ArchiveReaderOptions { Password = Password });
        ReadMembers(reader);
    }

    private static byte[] RepairVolumes(byte[] input) {
        try {
            return FolderInput.Pack(FolderInput.Unpack(input).Select(static file => (file.Name, Checksums.Repair(file.Data))));
        } catch (InvalidDataException) {
            return input;
        }
    }

    // What the repair writes has to be a clean archive that holds what the report lists.
    private static void Recover(byte[] bytes) {
        var output = new MemoryStream();
        ArchiveRecoveryResult result = ArchiveRecovery.Recover(new MemoryStream(bytes), output);
        try {
            using ArchiveReader reader = ArchiveReader.Open(new MemoryStream(output.ToArray()));
            if (reader.Entries.Count != result.Members.Count) {
                throw new InvalidOperationException($"The repaired archive holds {reader.Entries.Count} members, the report lists {result.Members.Count}.");
            }
            for (int index = 0; index < reader.Entries.Count && index < 64; index++) {
                if (reader.Entries[index].IsDirectory || reader.Entries[index].LinkTarget is not null) continue;
                using Stream member = reader.OpenRead(index);
                member.CopyTo(Stream.Null);
            }
        } catch (Exception exception) when (ContractExceptions.IsExpected(exception)) {
            throw new InvalidOperationException("The repaired archive cannot be read.", exception);
        }
    }

    private static void Extract(byte[] bytes) => FolderInput.InTemporaryFolder(folder => {
        string destination = Path.Combine(folder, "inside", "destination");
        var options = new ArchiveExtractionOptions { MaxExpandedBytes = 16 * 1024 * 1024, MaxEntryCount = 256 };
        try {
            ArchiveReader.Extract(new MemoryStream(bytes), destination, options);
        } finally {
            string[] outside = Directory.EnumerateFileSystemEntries(folder, "*", new EnumerationOptions { RecurseSubdirectories = true, AttributesToSkip = FileAttributes.ReparsePoint })
                .Where(path => path != destination && !path.StartsWith(destination + Path.DirectorySeparatorChar, StringComparison.Ordinal) && path != Path.Combine(folder, "inside")).ToArray();
            if (outside.Length != 0) throw new InvalidOperationException("Extraction wrote outside its folder: " + Path.GetRelativePath(folder, outside[0]));
        }
    });

    private static readonly ArchiveFormat[] WrittenFormats = [ArchiveFormat.Zip, ArchiveFormat.SevenZip, ArchiveFormat.Tar, ArchiveFormat.TarGZip, ArchiveFormat.TarBZip2,
        ArchiveFormat.TarXz, ArchiveFormat.TarZstandard, ArchiveFormat.TarLz4, ArchiveFormat.TarLzip, ArchiveFormat.Cab, ArchiveFormat.Cpio, ArchiveFormat.Ar, ArchiveFormat.Iso9660];

    // Brotli has no signature, so a tar file in it is only recognized by its name. The first bytes choose the format, the level and how the rest is cut into members.
    private static void WriteAndRead(byte[] bytes) {
        if (bytes.Length < 4) throw new InvalidDataException("The input is too short.");
        ArchiveFormat format = WrittenFormats[bytes[0] % WrittenFormats.Length];
        var options = new ArchiveWriterOptions { CompressionLevel = Level(bytes[1]), Timestamp = DateTimeOffset.UnixEpoch.AddYears(40) };
        int count = 1 + bytes[2] % 12, position = 4;
        var members = new List<(string Name, byte[] Content)>();
        for (int index = 0; index < count; index++) {
            int length = index == count - 1 ? bytes.Length - position : Math.Min(bytes.Length - position, bytes[Math.Min(position, bytes.Length - 1)] * (1 + bytes[3]));
            byte[] content = Repeat(bytes.AsSpan(position, length), 1 + (bytes[3] >> 5) * 7);
            position += length;
            members.Add(((format == ArchiveFormat.Ar ? "m" : "folder" + index % 3 + "/m") + index + ".bin", content));
        }
        var output = new MemoryStream();
        using (ArchiveWriter writer = ArchiveWriter.Create(output, format, options)) {
            foreach ((string name, byte[] content) in members) writer.Add(ArchiveWriteEntry.File(name, content));
            writer.Complete();
        }
        Written(format, () => {
            using ArchiveReader reader = ArchiveReader.Open(new MemoryStream(output.ToArray()));
            foreach ((string name, byte[] content) in members) {
                ArchiveEntry entry = reader.Entries.Single(entry => !entry.IsDirectory && string.Equals(entry.Path, name, StringComparison.OrdinalIgnoreCase));
                using Stream member = reader.OpenRead(entry.Ordinal);
                var read = new MemoryStream();
                member.CopyTo(read);
                Same(content, read.ToArray(), format + " member " + name);
            }
        });
    }

    private static readonly ArchiveCompression[] WrittenMethods = [ArchiveCompression.GZip, ArchiveCompression.BZip2, ArchiveCompression.Xz, ArchiveCompression.Lzip,
        ArchiveCompression.Zstandard, ArchiveCompression.Lz4, ArchiveCompression.Brotli];

    private static void CompressAndRead(byte[] bytes) {
        if (bytes.Length < 4) throw new InvalidDataException("The input is too short.");
        ArchiveCompression method = WrittenMethods[bytes[0] % WrittenMethods.Length];
        byte[] content = Repeat(bytes.AsSpan(4), 1 + bytes[2] % 64);
        var options = new ArchiveCompressionOptions { CompressionLevel = Level(bytes[1]) };
        if (method == ArchiveCompression.Zstandard && (bytes[3] & 1) != 0) {
            options.PartSize = 64 * 1024;
            options.ZstandardSeekTable = true;
        }
        var packed = new MemoryStream();
        ArchiveCodec.Compress(new MemoryStream(content), packed, method, options);
        Written(method, () => {
            var unpacked = new MemoryStream();
            ArchiveCodec.Decompress(new MemoryStream(packed.ToArray()), unpacked, new ArchiveDecompressionOptions { Method = method });
            Same(content, unpacked.ToArray(), method.ToString());
        });
    }

    private static ArchiveCompressionLevel Level(byte value) {
        ArchiveCompressionLevel[] levels = Enum.GetValues<ArchiveCompressionLevel>();
        return levels[value % levels.Length];
    }

    // Long matches and blocks past a window need more than a mutated input holds.
    private static byte[] Repeat(ReadOnlySpan<byte> content, int times) {
        times = Math.Min(times, 2 * 1024 * 1024 / Math.Max(1, content.Length) + 1);
        var output = new byte[content.Length * times];
        for (int index = 0; index < times; index++) {
            content.CopyTo(output.AsSpan(index * content.Length));
            if (content.Length > 0) output[index * content.Length] ^= (byte)(index * 31);
        }
        return output;
    }

    /// <summary>A refusal is a defect when OfficeIMO wrote the file itself.</summary>
    internal static void Written(object format, Action read) {
        try {
            read();
        } catch (Exception exception) when (ContractExceptions.IsExpected(exception)) {
            throw new InvalidOperationException("What was written as " + format + " cannot be read.", exception);
        }
    }

    private static void Same(byte[] expected, byte[] actual, string name) {
        if (!expected.AsSpan().SequenceEqual(actual)) throw new InvalidOperationException(name + " reads back differently from what was written.");
    }

    /// <summary>Hands out a few bytes at a time and cannot seek, like a download.</summary>
    private sealed class ForwardStream(byte[] content) : Stream {
        private readonly MemoryStream _content = new(content);

        public override bool CanRead => true;
        public override bool CanSeek => false;
        public override bool CanWrite => false;
        public override long Length => throw new NotSupportedException();
        public override long Position { get => throw new NotSupportedException(); set => throw new NotSupportedException(); }
        public override int Read(byte[] buffer, int offset, int count) => _content.Read(buffer, offset, Math.Min(count, 997));
        public override void Flush() { }
        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
        public override void SetLength(long value) => throw new NotSupportedException();
        public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();
    }
}
