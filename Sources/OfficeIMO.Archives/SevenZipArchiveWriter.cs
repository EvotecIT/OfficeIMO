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
    /// <summary>Compression for nonempty members: <see cref="ArchiveCompression.Lzma2"/> (the default),
    /// <see cref="ArchiveCompression.Lzma"/> or <see cref="ArchiveCompression.Stored"/>. LZMA2 keeps content that doesn't
    /// compress, such as photos, as it is.</summary>
    public ArchiveCompression Compression { get; set; } = ArchiveCompression.Lzma2;
    /// <summary>Optional instruction transform before compression. Starts at zero for each data folder
    /// and continues across solid members. Defaults to <see cref="ArchiveBranchFilter.None"/>.</summary>
    public ArchiveBranchFilter BranchFilter { get; set; }
    /// <summary>Groups files, in input order, into shared folders of up to <see cref="SolidBlockSize"/> bytes, so similar
    /// files compress against each other. Reading one file then decodes its folder. Unless set, this is true with LZMA and
    /// LZMA2 compression and false for stored content, where grouping saves nothing. False gives every nonempty file its
    /// own folder.</summary>
    public bool Solid {
        get => _solid ?? Compression != ArchiveCompression.Stored;
        set => _solid = value;
    }
    private bool? _solid;
    /// <summary>The most uncompressed bytes a folder shared by several files holds when <see cref="Solid"/> is on. Files are
    /// never split: one that does not fit starts the next folder, and one larger than this gets a folder to itself.
    /// Smaller blocks make reading single files cheaper; larger ones can compress better. <see cref="long.MaxValue"/> puts
    /// everything into one folder. Defaults to 16 MiB.</summary>
    public long SolidBlockSize { get; set; } = DefaultSolidBlockSize;
    internal const long DefaultSolidBlockSize = 16L * 1024 * 1024;
    /// <summary>Stores the archive header (names, sizes, times and attributes) LZMA-compressed, as 7-Zip does by default.
    /// The output stays deterministic. Unless set, it follows <see cref="Compression"/>: on for LZMA and LZMA2, and off for
    /// stored content, which keeps the header readable without decoding.</summary>
    public bool CompressHeader {
        get => _compressHeader ?? Compression != ArchiveCompression.Stored;
        set => _compressHeader = value;
    }
    private bool? _compressHeader;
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
        _solid = _solid,
        SolidBlockSize = SolidBlockSize,
        _compressHeader = _compressHeader,
        Password = Password,
        EncryptHeader = EncryptHeader,
        InitializationVectorSource = InitializationVectorSource
    });
}

/// <summary>Creates single-volume 7z archives with independent or solid Copy, LZMA and LZMA2 streams, optionally encrypted with 7z AES-256.</summary>
/// <remarks>Members retain their input order. Names use inline UTF-16, modification times use UTC FILETIME,
/// and each nonempty member has a CRC-32. Content is staged in temporary storage, so its size is bounded by disk space and
/// <see cref="OfficeOutputOptions.MaxOutputBytes"/>. The writer supports up to 200,000 entries and 32 MiB of encoded names.</remarks>
internal sealed class SevenZipArchiveWriter : ArchiveWriter {
    private const int MaxEntries = 200_000;
    // About what the record that describes a compressed header takes, so a header this short stays as it is.
    private const int HeaderRecordBytes = 100;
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
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(settings.SolidBlockSize);
        if (encryption.Password != null) SevenZipAes.ValidateWriterPassword(encryption.Password, nameof(options));
        _buffer = new ArchiveWriteBuffer(destination, leaveOpen, (output, entries) =>
            Write(output, entries, _buffer!.LargestGroup(settings.Solid ? settings.SolidBlockSize : 0), settings, settings.CompressionLevel, encryption, CancellationToken.None),
            settings.Compression != ArchiveCompression.Stored ? null : (_, total) => {
                // Stored content is never smaller in the archive, so it can stop before it fills temporary storage.
                if (total > settings.MaxOutputBytes) throw ArchiveOutputStream.TooLarge(settings.MaxOutputBytes);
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

    private static void Write(Stream destination, IReadOnlyList<ArchiveWriteEntry> entries, long largestFolder, SevenZipArchiveWriterOptions options,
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
        using var payloads = new ArchiveSpillStream(outputLimit: options.MaxOutputBytes);
        using var encoder = method != SevenZipCompressionMethod.Copy
            ? new LzmaArchiveEncoder(level, lzma1: method == SevenZipCompressionMethod.Lzma, largestFolder) : null;
        using SevenZipAesWriterKey? key = encryption.Password == null ? null
            : new SevenZipAesWriterKey(encryption.Password, encryption.IvSource, cancellationToken);
        using var folders = new SevenZipFolderWriter(payloads, encoder, branch, key, cancellationToken);
        List<SevenZipWriterHeader.Member> members = Stage(entries, options, folders, cancellationToken);
        using MemoryStream plainHeader = SevenZipWriterHeader.Create(members, folders.Folders, method, encoder, branch, cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        int headerDictionary = 0;
        using MemoryStream? codedHeader = options.CompressHeader && plainHeader.Length > HeaderRecordBytes
            ? EncodeHeader(plainHeader, out headerDictionary, cancellationToken) : null;
        SevenZipWriterHeader.Encryption? headerAes = null;
        using MemoryStream? encryptedHeader = encryption.Header && plainHeader.Length != 0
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
        using var encoder = new LzmaArchiveEncoder(ArchiveCompressionLevel.Fast, lzma1: true, plain.Length);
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

    /// <summary>Codes every member's content into folders and returns the members in their input order.</summary>
    private static List<SevenZipWriterHeader.Member> Stage(IReadOnlyList<ArchiveWriteEntry> entries, SevenZipArchiveWriterOptions options,
        SevenZipFolderWriter folders, CancellationToken token) {
        var members = new List<SevenZipWriterHeader.Member>(entries.Count);
        ArchivePaths paths = options.CreatePaths();
        long folderBytes = options.Solid ? options.SolidBlockSize : 0;
        long names = 0;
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
            long size = 0;
            uint crc = 0;
            if (!entry.IsDirectory) {
                // The entries read back from the writer's own copy, so every length is known.
                using Stream content = entry.OpenContent();
                if (folders.Size > folderBytes - content.Length) folders.CloseFolder();
                (size, crc) = folders.Add(content);
            }
            members.Add(new SevenZipWriterHeader.Member(name, entry.IsDirectory, size, crc, time.UtcDateTime.ToFileTimeUtc(), Attributes(entry)));
        }
        folders.CloseFolder();
        return members;
    }

    /// <summary>Windows attributes in the low word, with the Unix extension flag (0x8000) and the Unix type and mode above.</summary>
    private static uint Attributes(ArchiveWriteEntry entry) {
        int type = entry.Kind switch { ArchiveEntryKind.Directory => 0x4000, ArchiveEntryKind.SymbolicLink => 0xA000, _ => 0x8000 };
        uint windows = entry.IsDirectory ? 0x10u : 0x20u;
        return (uint)(type | entry.Mode) << 16 | 0x8000u | windows;
    }
}
