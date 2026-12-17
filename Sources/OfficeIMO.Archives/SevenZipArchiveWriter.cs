using OfficeIMO.Archives.Compression;
using System.Text;
using OfficeIMO.Archives.SevenZip;
using OfficeIMO.Core.Internal;
using OfficeIMO.Drawing;

namespace OfficeIMO.Archives;

/// <summary>The coder emitted by the deterministic 7z writer.</summary>
internal enum SevenZipCompressionMethod {
    /// <summary>Stores input bytes unchanged.</summary>
    Copy,
    /// <summary>Encodes LZMA2 chunks sharing the folder dictionary.</summary>
    Lzma2,
    /// <summary>Encodes one size-delimited LZMA stream per folder.</summary>
    Lzma
}

/// <summary>Compression, metadata and portable path settings for a deterministic 7z archive.</summary>
[PowerForge.Fluent.Fluent]
public sealed class SevenZipArchiveWriterOptions : ArchiveWriterOptions {
    /// <summary>Compression for nonempty members: <see cref="ArchiveCompression.Stored"/> (the default) or
    /// <see cref="ArchiveCompression.Lzma2"/> or <see cref="ArchiveCompression.Lzma"/>.</summary>
    public ArchiveCompression Compression { get; set; } = ArchiveCompression.Stored;
    /// <summary>Optional instruction transform before compression. Starts at zero for each data folder
    /// and continues across solid members. Defaults to <see cref="ArchiveBranchFilter.None"/>.</summary>
    public ArchiveBranchFilter BranchFilter { get; set; }
    /// <summary>Groups all nonempty files, in input order, into one folder of at most 256 MiB of decoded data.
    /// Defaults to false, which gives each nonempty file its own folder.</summary>
    public bool Solid { get; set; }
    /// <summary>Stores the archive header (names, sizes, times and attributes) LZMA-compressed, as 7-Zip does by default.
    /// The output stays deterministic. Defaults to false, which keeps the header readable without decoding.</summary>
    public bool CompressHeader { get; set; }
    /// <summary>When set, encrypts every data folder with 7z AES-256-CBC. The key is derived once per archive from the
    /// password's UTF-16LE code units with 2^19 SHA-256 rounds and no salt; each folder starts from a fresh random IV,
    /// so encrypted output differs on every run. An empty string is a valid password; null (the default) writes no encryption.
    /// Passwords are limited to 124 UTF-16 code units, the longest whose key derivation 7z readers in this library accept.
    /// Names, sizes and times stay readable unless <see cref="EncryptHeader"/> is also set.</summary>
    public string? Password { get; set; }
    /// <summary>Also encrypts the archive header, so names, sizes and times need the password, as 7-Zip's
    /// <c>-mhe=on</c> does. Requires <see cref="Password"/>. Defaults to false, matching 7-Zip, which leaves names
    /// listable without the password. Combine with <see cref="CompressHeader"/> to compress the header before encrypting it.</summary>
    public bool EncryptHeader { get; set; }
    /// <summary>Fills each 16-byte AES IV. Null uses a cryptographic random generator. Tests set it for repeatable output.</summary>
    internal Action<byte[]>? InitializationVectorSource { get; set; }

    /// <summary>Creates an independent copy.</summary>
    public new SevenZipArchiveWriterOptions Clone() => (SevenZipArchiveWriterOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() => CopySharedTo(new SevenZipArchiveWriterOptions {
        Compression = Compression,
        BranchFilter = BranchFilter,
        Solid = Solid,
        CompressHeader = CompressHeader,
        Password = Password,
        EncryptHeader = EncryptHeader,
        InitializationVectorSource = InitializationVectorSource
    });
}

/// <summary>Creates single-volume 7z archives with independent or solid Copy, LZMA and LZMA2 streams, optionally encrypted with 7z AES-256.</summary>
/// <remarks>Members retain their input order. Names use inline UTF-16, modification times use UTC FILETIME,
/// and each nonempty member has a CRC-32. Independent streams are limited to 448 MiB of decoded data
/// and 448 MiB of packed data in total, with a 256 MiB limit per member. Solid mode limits the decoded folder to 256 MiB.
/// The writer supports up to 200,000 entries and 32 MiB of encoded names.</remarks>
internal sealed class SevenZipArchiveWriter : ArchiveWriter {
    private const int MaxEntries = 200_000;
    private const long MaxMemberBytes = SevenZipFolder.MaximumFolderBytes;
    private const long MaxPayloadBytes = 448L * 1024 * 1024;
    private const long MaxNameBytes = 32L * 1024 * 1024;
    private static readonly Encoding NameEncoding = new UnicodeEncoding(false, false, true);

    private readonly ArchiveWriteBuffer _buffer;

    /// <summary>Starts an archive at the destination's current position. Entries are collected as they are added and
    /// written by <see cref="ArchiveWriter.Complete"/> or Dispose; file content is copied when it is added.</summary>
    public SevenZipArchiveWriter(Stream destination, SevenZipArchiveWriterOptions? options = null, bool leaveOpen = false)
        : base(ArchiveFormat.SevenZip, options) {
        SevenZipArchiveWriterOptions settings = options ?? new SevenZipArchiveWriterOptions();
        var encryption = new Encryption(settings.Password, settings.EncryptHeader, settings.InitializationVectorSource);
        if (encryption.Header && encryption.Password == null)
            throw new ArgumentException("EncryptHeader requires a Password.", nameof(options));
        if (encryption.Password != null) SevenZipAes.ValidateWriterPassword(encryption.Password, nameof(options));
        _buffer = new ArchiveWriteBuffer(destination, leaveOpen, (output, entries) =>
            Write(output, entries, settings, settings.CompressionLevel, encryption, CancellationToken.None), (entryBytes, totalBytes) => {
                ArchiveLimits.Check(entryBytes, MaxMemberBytes, "MaxEntryBytes");
                ArchiveLimits.Check(totalBytes, settings.Solid ? SevenZipFolder.MaximumFolderBytes : MaxPayloadBytes, "MaxExpandedBytes");
            });
    }

    /// <inheritdoc />
    private protected override void AddCore(ArchiveWriteEntry entry, CancellationToken cancellationToken) => _buffer.Add(entry, cancellationToken);

    /// <inheritdoc />
    internal void AddFile(string path, byte[] content, DateTimeOffset? lastWriteTime = null) {
        ArgumentNullException.ThrowIfNull(content);
        _buffer.Add(ArchiveWriteEntry.File(path, content, lastWriteTime), default);
    }

    /// <inheritdoc />
    internal void AddFile(string path, Stream content, DateTimeOffset? lastWriteTime = null,
        CancellationToken cancellationToken = default) => _buffer.AddFile(path, content, lastWriteTime, cancellationToken);

    /// <inheritdoc />
    internal void AddDirectory(string path, DateTimeOffset? lastWriteTime = null) =>
        _buffer.Add(ArchiveWriteEntry.Directory(path, lastWriteTime), default);

    /// <inheritdoc />
    private protected override void FinishCore() => _buffer.Finish();

    /// <inheritdoc />
    private protected override bool CoreFaulted => _buffer.Faulted;

    /// <inheritdoc />
    protected override void Dispose(bool disposing) {
        if (!disposing) return;
        try {
            FinishOnDispose();
        } finally {
            _buffer.Dispose();
        }
    }

    /// <summary>The encryption settings captured when the writer is created.</summary>
    private readonly record struct Encryption(string? Password, bool Header, Action<byte[]>? IvSource);

    private static void Write(Stream destination, IEnumerable<ArchiveWriteEntry> entries, SevenZipArchiveWriterOptions options,
        ArchiveCompressionLevel level, Encryption encryption, CancellationToken cancellationToken) {
        ArgumentNullException.ThrowIfNull(destination);
        ArgumentNullException.ThrowIfNull(entries);
        if (!destination.CanWrite) throw new ArgumentException("A writable destination stream is required.", nameof(destination));

        SevenZipCompressionMethod method = options.Compression switch {
            ArchiveCompression.Stored => SevenZipCompressionMethod.Copy,
            ArchiveCompression.Lzma2 => SevenZipCompressionMethod.Lzma2,
            ArchiveCompression.Lzma => SevenZipCompressionMethod.Lzma,
            _ => throw new ArgumentOutOfRangeException(nameof(options), "7z writing supports Stored, Lzma and Lzma2 compression.")
        };
        ArchiveBranchFilter branch = options.BranchFilter;
        if (branch != ArchiveBranchFilter.None) _ = BranchFilter.Alignment(branch);
        using var payloads = new ArchiveSpillStream();
        using var encoder = method != SevenZipCompressionMethod.Copy
            ? new LzmaArchiveEncoder(level, lzma1: method == SevenZipCompressionMethod.Lzma) : null;
        using SevenZipAesWriterKey? key = encryption.Password == null ? null
            : new SevenZipAesWriterKey(encryption.Password, encryption.IvSource, cancellationToken);
        var (members, solidFolder) = Stage(entries, options, branch, payloads, encoder, key, cancellationToken);
        using MemoryStream plainHeader = SevenZipWriterHeader.Create(members, method, encoder, solidFolder, branch, cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        int headerDictionary = 0;
        using MemoryStream? codedHeader = options.CompressHeader && plainHeader.Length != 0
            ? EncodeHeader(plainHeader, out headerDictionary, cancellationToken) : null;
        SevenZipWriterHeader.Encryption? headerAes = null;
        using MemoryStream? encryptedHeader = encryption.Header
            ? EncryptHeader(codedHeader ?? plainHeader, key!, out headerAes) : null;
        MemoryStream? storedHeader = encryptedHeader ?? codedHeader;
        using MemoryStream? encodedHeader = storedHeader == null ? null : SevenZipWriterHeader.CreateEncoded(payloads.Length,
            storedHeader.Length, plainHeader.Length, OfficeCrc32.Compute(plainHeader.GetBuffer(), 0, (int)plainHeader.Length),
            codedHeader == null ? null : headerDictionary, headerAes);
        MemoryStream nextHeader = encodedHeader ?? plainHeader;

        SevenZipWriterHeader.WriteSignature(destination, payloads.Length + (storedHeader?.Length ?? 0), nextHeader);
        payloads.CopyTo(destination, cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        storedHeader?.WriteTo(destination);
        nextHeader.WriteTo(destination);
    }

    /// <summary>Encrypts the plain or LZMA-coded header as the single packed stream of the encoded header folder.</summary>
    private static MemoryStream EncryptHeader(MemoryStream header, SevenZipAesWriterKey key, out SevenZipWriterHeader.Encryption? aes) {
        var output = new MemoryStream();
        using SevenZipAesWriteStream cipher = key.Open(output);
        cipher.Write(header.GetBuffer(), 0, (int)header.Length);
        cipher.Finish();
        aes = new SevenZipWriterHeader.Encryption(cipher.Properties, cipher.LogicalLength);
        return output;
    }

    /// <summary>Codes the plain header as one size-delimited LZMA stream. The level is fixed, independent of the payload
    /// level: headers are small and their gain comes from repeated name prefixes, which a 1 MiB dictionary covers.</summary>
    private static MemoryStream EncodeHeader(MemoryStream plain, out int dictionaryBytes, CancellationToken token) {
        var output = new MemoryStream();
        using var encoder = new LzmaArchiveEncoder(ArchiveCompressionLevel.Fast, lzma1: true);
        dictionaryBytes = encoder.DictionaryBytes;
        byte[] bytes = plain.GetBuffer();
        var chunk = new byte[encoder.ChunkBytes];
        for (int offset = 0; offset < plain.Length; offset += chunk.Length) {
            int count = (int)Math.Min(chunk.Length, plain.Length - offset);
            Buffer.BlockCopy(bytes, offset, chunk, 0, count);
            encoder.WriteChunk(output, chunk, count, token);
        }
        encoder.Finish(output);
        return output;
    }

    private static (List<SevenZipWriterHeader.Member> Members, SevenZipWriterHeader.SolidFolder? SolidFolder) Stage(
        IEnumerable<ArchiveWriteEntry> entries,
        SevenZipArchiveWriterOptions options, ArchiveBranchFilter branch, ArchiveSpillStream payloads, LzmaArchiveEncoder? encoder, SevenZipAesWriterKey? key,
        CancellationToken token) {
        SevenZipAesWriteStream? solidCipher = options.Solid ? key?.Open(payloads) : null;
        try {
            return Stage(entries, options, branch, payloads, encoder, key, solidCipher, token);
        } finally {
            solidCipher?.Dispose();
        }
    }

    /// <summary>Stages every member. With a key, each folder's coded bytes pass through its own AES stream, which
    /// <paramref name="solidCipher"/> is for the single solid folder.</summary>
    private static (List<SevenZipWriterHeader.Member> Members, SevenZipWriterHeader.SolidFolder? SolidFolder) Stage(
        IEnumerable<ArchiveWriteEntry> entries, SevenZipArchiveWriterOptions options, ArchiveBranchFilter branch, ArchiveSpillStream payloads,
        LzmaArchiveEncoder? encoder, SevenZipAesWriterKey? key, SevenZipAesWriteStream? solidCipher, CancellationToken token) {
        var members = new List<SevenZipWriterHeader.Member>();
        ArchivePaths paths = options.CreatePaths();
        var buffer = new byte[encoder?.ChunkBytes ?? 64 * 1024];
        byte[] input = branch == ArchiveBranchFilter.None ? buffer : new byte[65536];
        bool solid = options.Solid;
        long expandedLimit = solid ? SevenZipFolder.MaximumFolderBytes : MaxPayloadBytes;
        long names = 0, expanded = 0;
        int buffered = 0;
        uint folderCrc = OfficeCrc32.Begin();
        BranchFilter? filter = null;

        BranchFilter StartFilter(Stream target) {
            if (encoder == null) return new BranchFilter(branch, 0, target.Write, encode: true);
            // The filter may hold a partial instruction or emit several runs per input read.
            return new BranchFilter(branch, 0, (bytes, offset, count) => {
                while (count > 0) {
                    int take = Math.Min(count, buffer.Length - buffered);
                    Buffer.BlockCopy(bytes, offset, buffer, buffered, take);
                    buffered += take;
                    offset += take;
                    count -= take;
                    if (buffered == buffer.Length) {
                        encoder.WriteChunk(target, buffer, buffered, token);
                        buffered = 0;
                    }
                }
            }, encode: true);
        }

        token.ThrowIfCancellationRequested();
        foreach (ArchiveWriteEntry item in entries) {
            token.ThrowIfCancellationRequested();
            ArgumentNullException.ThrowIfNull(item);
            if (item.Kind == ArchiveEntryKind.HardLink) item.ThrowIfLink("7z");
            // A symbolic link is a file whose content is the target text and whose Unix type says link, as p7zip writes it.
            ArchiveWriteEntry entry = item.Kind == ArchiveEntryKind.SymbolicLink
                ? item.WithContent(() => new MemoryStream(Encoding.UTF8.GetBytes(item.LinkTarget!), writable: false)) : item;
            ArchiveLimits.Check(members.Count + 1, MaxEntries, "MaxEntryCount");
            string path = entry.IsDirectory ? paths.AddDirectory(entry.Path.TrimEnd('/', '\\')) : paths.Add(entry.Path);
            byte[] name = NameEncoding.GetBytes(path);
            ArchiveLimits.Add(ref names, name.Length + 2L, MaxNameBytes, "MaxMetadataBytes");
            DateTimeOffset time = options.Resolve(entry.LastWriteTime) ?? DateTimeOffset.FromUnixTimeSeconds(0);
            long fileTime = time.UtcDateTime.ToFileTimeUtc();
            long start = payloads.Length;
            long size = 0;
            uint crc = 0;
            SevenZipWriterHeader.Encryption? aes = null;
            if (!entry.IsDirectory) {
                using SevenZipAesWriteStream? cipher = solid ? null : key?.Open(payloads);
                Stream target = solidCipher ?? cipher ?? (Stream)payloads;
                if (branch != ArchiveBranchFilter.None) filter ??= StartFilter(target);
                (size, crc) = StageFile(entry, target, input, filter, expandedLimit - expanded, encoder, solid, ref buffered, ref folderCrc, token);
                if (!solid) {
                    filter?.Finish();
                    filter = null;
                }
                if (!solid && encoder != null && size != 0)
                    FinishFolder(target, encoder, buffer, ref buffered, token);
                if (cipher != null && size != 0) {
                    cipher.Finish();
                    aes = new SevenZipWriterHeader.Encryption(cipher.Properties, cipher.LogicalLength);
                }
            }
            ArchiveLimits.Check(payloads.Length, MaxPayloadBytes, "MaxPackedBytes");
            expanded += size;
            members.Add(new SevenZipWriterHeader.Member(name, entry.IsDirectory, size, solid ? 0 : payloads.Length - start, crc,
                fileTime, Attributes(entry), aes));
        }
        if (!solid || expanded == 0) return (members, null);
        filter?.Finish();
        Stream folder = solidCipher ?? (Stream)payloads;
        if (encoder != null) FinishFolder(folder, encoder, buffer, ref buffered, token);
        SevenZipWriterHeader.Encryption? folderAes = null;
        if (solidCipher != null) {
            solidCipher.Finish();
            folderAes = new SevenZipWriterHeader.Encryption(solidCipher.Properties, solidCipher.LogicalLength);
        }
        ArchiveLimits.Check(payloads.Length, MaxPayloadBytes, "MaxPackedBytes");
        uint decodedCrc = OfficeCrc32.Complete(folderCrc);
        // The packed CRC covers the stored bytes: ciphertext when the folder is encrypted.
        uint packedCrc = encoder == null && solidCipher == null && filter == null ? decodedCrc : ComputePackedCrc(payloads, buffer, token);
        return (members, new SevenZipWriterHeader.SolidFolder(expanded, payloads.Length, decodedCrc, packedCrc, folderAes));
    }

    /// <summary>Windows attributes in the low word, with the Unix extension flag (0x8000) and the Unix type and mode above.</summary>
    private static uint Attributes(ArchiveWriteEntry entry) {
        int type = entry.Kind switch { ArchiveEntryKind.Directory => 0x4000, ArchiveEntryKind.SymbolicLink => 0xA000, _ => 0x8000 };
        uint windows = entry.IsDirectory ? 0x10u : 0x20u;
        return (uint)(type | entry.Mode) << 16 | 0x8000u | windows;
    }

    private static (long Size, uint Crc) StageFile(ArchiveWriteEntry entry, Stream destination, byte[] buffer, BranchFilter? filter, long aggregateRemaining,
        LzmaArchiveEncoder? encoder, bool solid, ref int buffered, ref uint folderCrc, CancellationToken token) {
        long length = 0;
        if (entry.KnownLength is long known) {
            ArchiveLimits.Check(known, MaxMemberBytes, "MaxEntryBytes");
            ArchiveLimits.Check(known, aggregateRemaining, "MaxExpandedBytes");
        }

        using Stream source = entry.OpenContent();
        if (!source.CanRead) throw new ArgumentException("A readable entry stream is required.", nameof(entry));
        uint crc = OfficeCrc32.Begin();
        while (true) {
            token.ThrowIfCancellationRequested();
            int offset = filter == null ? buffered : 0;
            int count = source.Read(buffer, offset, buffer.Length - offset);
            if (count == 0) break;
            ArchiveLimits.Add(ref length, count, MaxMemberBytes, "MaxEntryBytes");
            ArchiveLimits.Check(length, aggregateRemaining, "MaxExpandedBytes");
            crc = OfficeCrc32.Append(crc, buffer, offset, count);
            if (solid) folderCrc = OfficeCrc32.Append(folderCrc, buffer, offset, count);
            if (filter != null) filter.Write(buffer, 0, count);
            else if (encoder == null) destination.Write(buffer, 0, count);
            else {
                buffered += count;
                if (buffered == buffer.Length) {
                    encoder.WriteChunk(destination, buffer, buffered, token);
                    buffered = 0;
                }
            }
        }
        return (length, OfficeCrc32.Complete(crc));
    }

    private static void FinishFolder(Stream destination, LzmaArchiveEncoder encoder, byte[] buffer, ref int buffered,
        CancellationToken token) {
        if (buffered != 0) encoder.WriteChunk(destination, buffer, buffered, token);
        encoder.Finish(destination);
        buffered = 0;
    }

    private static uint ComputePackedCrc(ArchiveSpillStream payloads, byte[] buffer, CancellationToken token) {
        long position = payloads.Position;
        payloads.Position = 0;
        try {
            uint crc = OfficeCrc32.Begin();
            while (true) {
                token.ThrowIfCancellationRequested();
                int count = payloads.Read(buffer, 0, buffer.Length);
                if (count == 0) return OfficeCrc32.Complete(crc);
                crc = OfficeCrc32.Append(crc, buffer, 0, count);
            }
        } finally {
            payloads.Position = position;
        }
    }
}
