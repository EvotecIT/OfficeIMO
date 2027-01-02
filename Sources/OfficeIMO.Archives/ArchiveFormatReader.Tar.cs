using OfficeIMO.Internal;
using OfficeIMO.Archives.Compression;
using OfficeIMO.Core.Internal;

namespace OfficeIMO.Archives;

internal static partial class ArchiveFormatReader {
    /// <summary>Reads the selected regular files of a TAR, plain or compressed with gzip, Zstandard, xz, lzip, LZ4 or bzip2, from bytes, with the same path
    /// safety, collision and limit checks as extraction. Links, devices and directories are not returned; use
    /// <see cref="ListTar(Stream, ArchiveMemberReadOptions?, CancellationToken)"/> for their metadata.</summary>
    /// <exception cref="OfficeLimitExceededException">A configured or managed admission ceiling is exhausted.</exception>
    /// <exception cref="OfficeInvalidFileException">The archive is corrupt, truncated or unsafe.</exception>
    /// <exception cref="OfficeInvalidFileException">The Zstandard, xz, lzip, LZ4 or bzip2 wrapper is corrupt or truncated.</exception>
    /// <exception cref="NotSupportedException">The input is not TAR, or uses an unsupported sparse or multi-volume layout.</exception>
    public static IReadOnlyList<ArchiveMemberData> ReadTar(byte[] bytes, ArchiveMemberReadOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(bytes);
        var limits = (options ?? new ArchiveMemberReadOptions()).Limits();
        cancellationToken.ThrowIfCancellationRequested();
        ArchiveLimits.Check(bytes.LongLength, limits.Input, nameof(ArchiveMemberReadOptions.MaxInputBytes));
        limits.Operation.AdmitInput(bytes.LongLength);
        using var source = new MemoryStream(bytes, writable: false);
        return ReadTar(source, limits, cancellationToken);
    }

    /// <summary>Reads the selected regular files of a plain or compressed TAR from the stream's current position to EOF.
    /// Supports nonseekable streams, leaves the caller's stream open and advances it by the bytes read.</summary>
    /// <exception cref="OfficeLimitExceededException">A configured or managed admission ceiling is exhausted.</exception>
    /// <exception cref="OfficeInvalidFileException">The archive is corrupt, truncated or unsafe.</exception>
    /// <exception cref="OfficeInvalidFileException">The Zstandard, xz, lzip, LZ4 or bzip2 wrapper is corrupt or truncated.</exception>
    /// <exception cref="NotSupportedException">The input is not TAR, or uses an unsupported sparse or multi-volume layout.</exception>
    public static IReadOnlyList<ArchiveMemberData> ReadTar(Stream source, ArchiveMemberReadOptions? options = null,
        CancellationToken cancellationToken = default) => ReadTar(source, options, rejectLinks: false, cancellationToken);

    internal static IReadOnlyList<ArchiveMemberData> ReadTar(Stream source, ArchiveMemberReadOptions? options,
        bool rejectLinks, CancellationToken cancellationToken) {
        ArgumentNullException.ThrowIfNull(source);
        var limits = (options ?? new ArchiveMemberReadOptions()).Limits();
        using Stream snapshot = Snapshot(source, limits, cancellationToken);
        return ReadTar(snapshot, limits, cancellationToken, rejectLinks);
    }

    /// <summary>Lists every member of a plain or compressed TAR, including directories, symbolic and hard links with their authored
    /// targets, and device records, without reading file content or validating names as output paths.
    /// Reads from the stream's current position to EOF and leaves the stream open.</summary>
    /// <exception cref="OfficeLimitExceededException">A configured or managed admission ceiling is exhausted.</exception>
    /// <exception cref="OfficeInvalidFileException">The archive is corrupt or truncated.</exception>
    /// <exception cref="OfficeInvalidFileException">The Zstandard, xz, lzip, LZ4 or bzip2 wrapper is corrupt or truncated.</exception>
    /// <exception cref="NotSupportedException">The input is not TAR, or uses an unsupported sparse or multi-volume layout.</exception>
    public static IReadOnlyList<TarArchiveEntry> ListTar(Stream source, ArchiveMemberReadOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(source);
        var limits = (options ?? new ArchiveMemberReadOptions()).Limits();
        using Stream snapshot = Snapshot(source, limits, cancellationToken);
        using TarSource tar = TarSource.Open(snapshot, limits, cancellationToken);
        return Array.AsReadOnly(TarArchiveContent.ReadDirectory(tar.Stream, limits, cancellationToken).ToArray());
    }

    private static IReadOnlyList<ArchiveMemberData> ReadTar(Stream source, ArchiveLimits limits, CancellationToken token, bool rejectLinks = false) {
        using TarSource tar = TarSource.Open(source, limits, token);
        var files = new List<ArchiveMemberData>();
        foreach (var (entry, path) in tar.SelectFiles(limits, token, rejectLinks).OrderBy(item => item.Path, StringComparer.Ordinal)) {
            ArchiveLimits.Check(entry.Length, Math.Min(limits.Entry, int.MaxValue), nameof(ArchiveMemberReadOptions.MaxEntryBytes));
            var data = new byte[entry.Length];
            using var payload = entry.OpenPayload(tar.Stream, token);
            TarArchiveContent.ReadExactly(payload, data, token);
            files.Add(new ArchiveMemberData(path, data));
        }
        token.ThrowIfCancellationRequested();
        return files.AsReadOnly();
    }

    /// <summary>Copies a readable stream from its current position to EOF into a seekable snapshot under the input limit.</summary>
    internal static Stream Snapshot(Stream source, ArchiveLimits limits, CancellationToken token, long? remainingInput = null,
        int memoryLimit = ArchiveSpillStream.DefaultMemoryLimit) {
        var snapshot = new ArchiveSpillStream(memoryLimit);
        try {
            AppendSnapshot(source, snapshot, limits, new byte[81920], token, remainingInput);
            snapshot.Position = 0;
            return snapshot;
        } catch { snapshot.Dispose(); throw; }
    }

    /// <summary>Appends one source to the same bounded snapshot without rewinding the source.</summary>
    internal static void AppendSnapshot(Stream source, ArchiveSpillStream snapshot, ArchiveLimits limits, byte[] buffer,
        CancellationToken token, long? maximumLength = null) {
        if (!source.CanRead) throw new ArgumentException("A readable stream is required.", nameof(source));
        snapshot.Position = snapshot.Length;
        limits.Operation.AdmitInput(0);
        while (true) {
            token.ThrowIfCancellationRequested();
            long remaining = (maximumLength ?? limits.Input) - snapshot.Length;
            long readBudget = Math.Min(remaining, limits.Operation.RemainingInputBytes);
            int read = source.Read(buffer, 0, readBudget >= buffer.Length ? buffer.Length : (int)readBudget + 1);
            // A read can request cancellation as it returns; nothing it delivered is charged or limited after that.
            token.ThrowIfCancellationRequested();
            if (read == 0) break;
            if (read > remaining) throw ArchiveLimits.Exceeded(nameof(ArchiveMemberReadOptions.MaxInputBytes), limits.Input);
            limits.Operation.AdmitInput(read);
            snapshot.Write(buffer, 0, read);
        }
    }
}

/// <summary>A seekable, uncompressed TAR stream over a plain input or one compressed with gzip, Zstandard, xz, lzip or LZ4.
/// Compressed input that holds something other than a TAR is a single compressed file.</summary>
internal sealed class TarSource : IDisposable {
    private readonly ArchiveSpillStream? _decompressed;
    private TarSource(Stream stream, ArchiveSpillStream? decompressed, bool isTar, StreamCodec codec = StreamCodec.None,
        GZipReadResult? gzip = null, bool checksummed = false, long decodeWork = 0, ZstandardSeekTable? seekTable = null,
        ZstandardSeekableWork? seekableWork = null) {
        Stream = stream;
        SeekTable = seekTable;
        SeekableWork = seekableWork;
        _decompressed = decompressed;
        IsTar = isTar;
        Codec = codec;
        GZip = gzip; Checksummed = checksummed; DecodeWork = decodeWork;
    }
    private TarSource(ArchiveSpillStream staged, bool isTar, StreamCodec codec, GZipReadResult gzip, long decodeWork)
        : this(staged, staged, isTar, codec, gzip, checksummed: true, decodeWork) { }
    internal Stream Stream { get; }
    internal StreamCodec Codec { get; }
    internal bool Checksummed { get; }
    internal long DecodeWork { get; }
    internal GZipReadResult? GZip { get; }
    internal string? StoredName => GZip?.FileName;
    internal bool Compressed => _decompressed != null;
    /// <summary>Whether <see cref="Stream"/> is a TAR archive; otherwise it is the content of a single compressed file.</summary>
    internal bool IsTar { get; }
    /// <summary>The seek table of a single Zstandard-compressed file that is decoded a frame at a time rather than staged.</summary>
    internal ZstandardSeekTable? SeekTable { get; }
    /// <summary>Decode work of every stream read through <see cref="SeekTable"/>, classification included.</summary>
    internal ZstandardSeekableWork? SeekableWork { get; }

    /// <summary>Digests that a Debian package declares for its files, by path below the root.</summary>
    internal Dictionary<string, LinuxPackages.PackageHash>? Digests { get; set; }

    internal List<TarArchiveEntry> ReadDirectory(ArchiveLimits limits, CancellationToken token) {
        List<TarArchiveEntry> entries = TarArchiveContent.ReadDirectory(Stream, limits, token);
        if (Digests is { Count: > 0 } digests) {
            foreach (TarArchiveEntry entry in entries) {
                if (entry.Kind == ArchiveEntryKind.File && digests.TryGetValue(LinuxPackages.LinuxPackageText.FileKey(entry.Name), out var digest))
                    entry.Digest = digest;
            }
        }
        return entries;
    }

    /// <summary>Takes ownership of content decoded elsewhere, which is a TAR or, for the caller to refuse, something else.</summary>
    internal static TarSource Staged(ArchiveSpillStream staged, StreamCodec codec, long decodeWork, CancellationToken token) {
        var head = new byte[1024];
        staged.Position = 0;
        int length = Fill(staged, head, token);
        bool tar = OfficeTarFormat.IsHeader(head, length) || TarArchiveContent.IsEmptyArchive(staged, head, length, token);
        staged.Position = 0;
        return new TarSource(staged, staged, tar, codec, decodeWork: decodeWork);
    }

    /// <summary>Opens a seekable TAR positioned at its start, plain or compressed.</summary>
    internal static TarSource Open(Stream source, ArchiveLimits limits, CancellationToken token) {
        TarSource content = OpenContent(source, limits, token);
        if (content.IsTar) return content;
        bool compressed = content.Compressed;
        content.Dispose();
        throw new NotSupportedException(compressed ? "The compressed content is not a TAR archive."
            : "A TAR archive is required, plain or compressed with gzip, Zstandard, xz, lzip or LZ4.");
    }

    /// <summary>Opens a seekable input positioned at its start. Compressed input is decompressed once into private staging,
    /// charged to <paramref name="limits"/> and bounded by MaxExpandedBytes plus 8 KiB of header, extended-header and
    /// padding allowance per permitted entry and 1 MiB for the end-of-archive record; the staged content is then
    /// classified as a TAR or a single file. Named Brotli input already identifies which structure to read.
    /// With <paramref name="inventory"/> a single file is bounded by MaxExpandedBytes alone, because MaxEntryBytes applies
    /// when it is read, and one compressed as Zstandard with a seek table is opened in place, decoding each frame only when
    /// it is read; TAR content and streams without a usable seek table are staged as usual.</summary>
    internal static TarSource OpenContent(Stream source, ArchiveLimits limits, CancellationToken token,
        StreamCodec knownWrapper = StreamCodec.None, ArchiveBlockBudget? budget = null, bool namedBrotliTar = false,
        bool inventory = false) {
        source.Position = 0;
        budget ??= new ArchiveBlockBudget(limits);
        StreamCodec codec = knownWrapper;
        if (codec == StreamCodec.None) {
            var head = new byte[1024];
            int length = Fill(source, head, token);
            source.Position = 0;
            // A checksum-valid TAR header wins over magic appearing in a member name.
            if (OfficeTarFormat.IsHeader(head, length)) return new TarSource(source, null, isTar: true);
            codec = StreamCodecs.ResolveSkippable(StreamCodecs.Detect(head, length), head, length, source, budget, token);
            if (codec == StreamCodec.None) {
                bool emptyTar = TarArchiveContent.IsEmptyArchive(source, head, length, token);
                source.Position = 0;
                return new TarSource(source, null, emptyTar);
            }
        }
        if (inventory && codec == StreamCodec.Zstandard && OpenSeekable(source, limits, budget, token) is { } single) return single;
        source.Position = 0;
        var (fileLimit, fileLimitName) = SingleFileLimit(limits, inventory);
        int memoryLimit = StagingMemory(source.Length);
        var staged = new ArchiveSpillStream(memoryLimit);
        try {
            if (codec == StreamCodec.LzmaAlone) {
                limits.Operation.AdmitEntries(1);
                LzmaMemberDecoder.DecodeAlone(source, staged, limits, budget, token, fileLimit, fileLimitName);
                staged.Position = 0;
                return new TarSource(staged, staged, isTar: false, codec, decodeWork: budget.Work);
            }
            long cap = Saturating(Saturating(limits.Expanded, 8192L * limits.Entries), 1024L * 1024);
            if (codec == StreamCodec.Brotli) {
                BrotliArchive.Decode(source, staged, namedBrotliTar ? cap : fileLimit,
                    namedBrotliTar ? nameof(ArchiveReaderOptions.MaxExpandedBytes) : fileLimitName,
                    limits, budget, select: false, token);
                staged.Position = 0;
                return new TarSource(staged, staged, isTar: namedBrotliTar, codec, decodeWork: budget.Work);
            }
            // The content is classified as it is decoded, so a single file is held to its own limit before it can use the
            // TAR allowance.
            var classifier = new ClassifyingStream(staged, fileLimit, fileLimitName, token);
            long attempted = 0, before = budget.Work;
            if (codec == StreamCodec.GZip) {
                GZipReadResult? once = GZipContent.TryDecompressOnce(source, classifier, cap, memoryLimit, budget, token, out byte[]? content, out attempted);
                if (once != null) {
                    if (content != null && OfficeTarFormat.IsHeader(content, content.Length)) {
                        staged.Dispose();
                        return new TarSource(new ArchiveSpillStream(new ArraySegment<byte>(content)), isTar: true, codec, once, budget.Work);
                    }
                    if (content != null) classifier.Write(content, 0, content.Length);
                    bool isTar = classifier.Complete();
                    staged.Position = 0;
                    return new TarSource(staged, isTar, codec, once, budget.Work);
                }
                staged.Reset();
                classifier = new ClassifyingStream(staged, fileLimit, fileLimitName, token);
            }
            if (codec == StreamCodec.Zstandard) {
                bool checksum = StreamCodecs.DecompressZstandardTar(source, classifier, cap, memoryLimit, limits, budget, token, out ArraySegment<byte> kept);
                if (kept.Array != null) {
                    staged.Dispose();
                    staged = new ArchiveSpillStream(kept);
                }
                bool isTar = kept.Array != null || classifier.Complete();
                staged.Position = 0;
                return new TarSource(staged, staged, isTar, codec, checksummed: checksum, decodeWork: budget.Work);
            }
            try {
                var (gzip, work, checksummed) = StreamCodecs.Decompress(codec, source, classifier, cap, limits, budget, token);
                bool tar = classifier.Complete();
                staged.Position = 0;
                return new TarSource(staged, staged, tar, codec, gzip, checksummed, work);
            } catch {
                // The attempt in one pass got at most as far as the error that is reported now.
                budget.Spend(Math.Min(attempted, budget.Work - before));
                throw;
            }
        } catch { staged.Dispose(); throw; }
    }

    /// <summary>How much decoded content stays in memory. Content that is large for its compressed size gets no more than any
    /// other staging, so that a small input can't take much memory; the rest goes up to the size that input snapshots have.</summary>
    private static int StagingMemory(long compressed) => (int)Math.Max(ArchiveSpillStream.DefaultMemoryLimit,
        Math.Min(LargestStagingMemory, 16 * Math.Min(compressed, LargestStagingMemory)));

    private const long LargestStagingMemory = 64 * 1024 * 1024;

    /// <summary>The limit that a compressed single file must keep while it is decoded, and its name.</summary>
    private static (long Bytes, string Name) SingleFileLimit(ArchiveLimits limits, bool inventory) =>
        inventory || limits.Entry > limits.Expanded ? (limits.Expanded, nameof(ArchiveReaderOptions.MaxExpandedBytes))
            : (limits.Entry, nameof(ArchiveReaderOptions.MaxEntryBytes));

    /// <summary>Returns a single file read through its seek table, or null when the stream has no usable table or its
    /// first 512 decoded bytes could start a TAR, which is staged and classified as usual. The frames decoded to decide
    /// stay counted in <paramref name="budget"/> when the stream is staged.</summary>
    private static TarSource? OpenSeekable(Stream source, ArchiveLimits limits, ArchiveBlockBudget budget, CancellationToken token) {
        ZstandardSeekTable? table = ZstandardSeekTable.TryRead(source, limits.Window, token);
        if (table == null) return null;
        var work = new ZstandardSeekableWork(budget.Work);
        var head = new byte[512];
        int length;
        using (var probe = new ZstandardSeekableStream(source, table, limits, work, ownsSource: false, token)) {
            length = probe.ReadAtLeast(head, head.Length, throwOnEndOfStream: false);
        }
        if (length == head.Length && (OfficeTarFormat.IsHeader(head, length) || OfficeTarFormat.IsZeroBlock(head))) {
            budget.AddCharged(work.Total - budget.Work);
            return null;
        }
        // A single file is held to the same limits as one classified while it is staged.
        ArchiveLimits.Check(table.Length, limits.Expanded, nameof(ArchiveReaderOptions.MaxExpandedBytes));
        var content = new ZstandardSeekableStream(source, table, limits, work, ownsSource: false);
        return new TarSource(content, null, isTar: false, StreamCodec.Zstandard, checksummed: table.Checksummed,
            seekTable: table, seekableWork: work);
    }

    /// <summary>Classifies decoded content as it arrives and stages it. A checksum-valid first header makes a TAR; any other
    /// first block makes a single file, held to the given limit. A zero first block is
    /// either an empty TAR or a single file, never a TAR with members, so its zeros are counted rather than staged until a
    /// nonzero byte makes it a file or the end shows an empty TAR: at least two whole zero blocks and nothing else.</summary>
    internal sealed class ClassifyingStream : OfficeForwardWriteStream {
        private static readonly byte[] Zeros = new byte[81920];
        private readonly Stream _inner;
        private readonly long _limit;
        private readonly string _limitName;
        private readonly CancellationToken _token;
        private readonly byte[] _head = new byte[512];
        private int _headLength;
        private long _zeros;
        private State _state;
        private long _written;

        private enum State { Head, Zeros, Tar, Single }

        internal ClassifyingStream(Stream inner, long limit, string limitName, CancellationToken token = default) {
            _inner = inner;
            _token = token;
            _limit = limit;
            _limitName = limitName;
        }

        public override void Write(byte[] buffer, int offset, int count) {
            if (_state == State.Head) {
                int head = Math.Min(count, _head.Length - _headLength);
                Buffer.BlockCopy(buffer, offset, _head, _headLength, head);
                _headLength += head;
                offset += head;
                count -= head;
                if (_headLength < _head.Length) return;
                if (OfficeTarFormat.IsHeader(_head, _headLength)) {
                    _state = State.Tar;
                    Stage(_head, 0, _headLength);
                } else if (OfficeTarFormat.IsZeroBlock(_head)) {
                    _state = State.Zeros;
                    _zeros = _headLength;
                } else {
                    _state = State.Single;
                    Stage(_head, 0, _headLength);
                }
            }
            if (count == 0) return;
            if (_state == State.Zeros) {
                int zeros = 0;
                while (zeros < count && buffer[offset + zeros] == 0) zeros++;
                _zeros += zeros;
                if (zeros == count) return;
                _state = State.Single;
                StageZeros(_zeros);
                offset += zeros;
                count -= zeros;
            }
            Stage(buffer, offset, count);
        }

        /// <summary>Finishes classification after the last decoded byte and returns whether the content is a TAR.</summary>
        internal bool Complete() {
            _token.ThrowIfCancellationRequested();
            if (_state == State.Head) {
                _state = State.Single;
                Stage(_head, 0, _headLength);
            } else if (_state == State.Zeros) {
                if (_zeros >= 1024 && _zeros % 512 == 0) {
                    // An empty TAR: the two end-of-archive blocks stand for the whole zero padding.
                    _state = State.Tar;
                    _inner.Write(Zeros, 0, 1024);
                } else {
                    _state = State.Single;
                    StageZeros(_zeros);
                }
            }
            return _state == State.Tar;
        }

        private void StageZeros(long count) {
            Admit(count);
            while (count > 0) {
                _token.ThrowIfCancellationRequested();
                int chunk = (int)Math.Min(count, Zeros.Length);
                _inner.Write(Zeros, 0, chunk);
                _written += chunk;
                count -= chunk;
            }
        }

        private void Stage(byte[] buffer, int offset, int count) {
            Admit(count);
            _inner.Write(buffer, offset, count);
            _written += count;
        }

        private void Admit(long count) {
            if (_state == State.Single && count > _limit - _written) throw ArchiveLimits.Exceeded(_limitName, _limit);
        }

        public override long Length => _written;
        public override long Position { get => _written; set => throw new NotSupportedException(); }
        public override void Flush() => _inner.Flush();
    }

    /// <summary>Validates every member path, then returns the selected regular files. Selected links go to
    /// <paramref name="link"/> when it is set. Other selected links and special files fail when the caller requires regular
    /// files, otherwise they are skipped.</summary>
    internal List<(TarArchiveEntry Entry, string Path)> SelectFiles(ArchiveLimits limits, CancellationToken token, bool rejectLinks,
        Action<TarArchiveEntry, string>? directory = null, Action<TarArchiveEntry, string>? link = null) {
        List<TarArchiveEntry> entries = ReadDirectory(limits, token);
        var paths = new ArchivePaths(limits);
        var selected = new List<(TarArchiveEntry, string)>();
        long declared = 0;
        foreach (TarArchiveEntry entry in entries) {
            token.ThrowIfCancellationRequested();
            if (TarArchiveContent.IsRootAttributes(entry.Name, entry.Kind)) continue;
            string? name = TarArchiveContent.RelativeName(entry.Name);
            if (name == null) {
                if (entry.Kind == ArchiveEntryKind.Directory) continue;
                throw ArchiveCorruption.Create("A TAR member has an empty name.");
            }
            if (entry.Kind == ArchiveEntryKind.Directory) {
                if (paths.Select(name, ArchiveEntryKind.Directory) is { } directoryPath) directory?.Invoke(entry, directoryPath);
                continue;
            }
            if (paths.Select(name, entry.Kind) is not { } path) continue;
            if (entry.Kind != ArchiveEntryKind.File) {
                if (link != null && entry.Kind is ArchiveEntryKind.SymbolicLink or ArchiveEntryKind.HardLink) {
                    link(entry, path);
                    continue;
                }
                if (rejectLinks) throw ArchiveCorruption.Create("TAR member '" + path + "' is a " + Describe(entry.Kind)
                    + "; selected members must be regular files. Exclude it with IncludeFile.");
                continue;
            }
            limits.CheckEntry(entry.Length);
            ArchiveLimits.Add(ref declared, entry.Length, limits.Expanded, nameof(ArchiveExtractionOptions.MaxExpandedBytes));
            selected.Add((entry, path));
        }
        foreach (var (entry, _) in selected) limits.Operation.ReserveRead(entry.Length, entry.ReadExpansion(Compressed), entry.Length);
        return selected;
    }

    private static string Describe(ArchiveEntryKind kind) => kind == ArchiveEntryKind.SymbolicLink ? "symbolic link"
        : kind == ArchiveEntryKind.HardLink ? "hard link" : "device or FIFO";

    private static long Saturating(long left, long right) => left > long.MaxValue - right ? long.MaxValue : left + right;

    private static int Fill(Stream source, byte[] buffer, CancellationToken token) {
        int total = 0;
        while (total < buffer.Length) {
            token.ThrowIfCancellationRequested();
            int read = source.Read(buffer, total, buffer.Length - total);
            if (read == 0) break;
            total += read;
        }
        token.ThrowIfCancellationRequested();
        return total;
    }

    public void Dispose() => _decompressed?.Dispose();
}
