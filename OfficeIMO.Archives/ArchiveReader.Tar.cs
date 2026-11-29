using OfficeIMO.Core.Internal;

namespace OfficeIMO.Archives;

public static partial class ArchiveReader {
    /// <summary>Reads the selected regular files of a TAR, plain or compressed with gzip, Zstandard, xz or lzip (.tar.gz, .tar.zst, .tar.xz, .tar.lz), from bytes, with the same path
    /// safety, collision and limit checks as extraction. Links, devices and directories are not returned; use
    /// <see cref="ListTar(Stream, ArchiveReadOptions?, CancellationToken)"/> for their metadata.</summary>
    /// <exception cref="OfficeInspectionResourceLimitException">A configured or managed admission ceiling is exhausted.</exception>
    /// <exception cref="InvalidDataException">The archive is corrupt, truncated or unsafe.</exception>
    /// <exception cref="ArchiveCorruptionException">The Zstandard, xz or lzip wrapper is corrupt or truncated.</exception>
    /// <exception cref="NotSupportedException">The input is not TAR, or uses sparse or multi-volume members.</exception>
    public static IReadOnlyList<ArchiveEntryData> ReadTar(byte[] bytes, ArchiveReadOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(bytes);
        var limits = (options ?? new ArchiveReadOptions()).Limits();
        ArchiveLimits.Check(bytes.LongLength, limits.Input, nameof(ArchiveReadOptions.MaxInputBytes));
        limits.Operation.AdmitInput(bytes.LongLength);
        using var source = new MemoryStream(bytes, writable: false);
        return ReadTar(source, limits, cancellationToken);
    }

    /// <summary>Reads the selected regular files of a plain or compressed TAR from the stream's current position to EOF.
    /// Supports nonseekable streams, leaves the caller's stream open and advances it by the bytes read.</summary>
    /// <exception cref="OfficeInspectionResourceLimitException">A configured or managed admission ceiling is exhausted.</exception>
    /// <exception cref="InvalidDataException">The archive is corrupt, truncated or unsafe.</exception>
    /// <exception cref="ArchiveCorruptionException">The Zstandard, xz or lzip wrapper is corrupt or truncated.</exception>
    /// <exception cref="NotSupportedException">The input is not TAR, or uses sparse or multi-volume members.</exception>
    public static IReadOnlyList<ArchiveEntryData> ReadTar(Stream source, ArchiveReadOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(source);
        var limits = (options ?? new ArchiveReadOptions()).Limits();
        using Stream snapshot = Snapshot(source, limits, cancellationToken);
        return ReadTar(snapshot, limits, cancellationToken);
    }

    /// <summary>Lists every member of a plain or compressed TAR, including directories, symbolic and hard links with their authored
    /// targets, and device records, without reading file content or validating names as output paths.
    /// Reads from the stream's current position to EOF and leaves the stream open.</summary>
    /// <exception cref="OfficeInspectionResourceLimitException">A configured or managed admission ceiling is exhausted.</exception>
    /// <exception cref="InvalidDataException">The archive is corrupt or truncated.</exception>
    /// <exception cref="ArchiveCorruptionException">The Zstandard, xz or lzip wrapper is corrupt or truncated.</exception>
    /// <exception cref="NotSupportedException">The input is not TAR, or uses sparse or multi-volume members.</exception>
    public static IReadOnlyList<TarArchiveEntry> ListTar(Stream source, ArchiveReadOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(source);
        var limits = (options ?? new ArchiveReadOptions()).Limits();
        using Stream snapshot = Snapshot(source, limits, cancellationToken);
        using TarSource tar = TarSource.Open(snapshot, limits, cancellationToken);
        return Array.AsReadOnly(TarArchiveContent.ReadDirectory(tar.Stream, limits, cancellationToken).ToArray());
    }

    private static IReadOnlyList<ArchiveEntryData> ReadTar(Stream source, ArchiveLimits limits, CancellationToken token) =>
        Array.AsReadOnly(ReadTarMembers(source, limits, null, token).Select(member => new ArchiveEntryData(member.Path, member.Data!)).ToArray());

    /// <summary>Reads selected TAR members, asking <paramref name="admit"/> before each payload is allocated. A member the
    /// callback declines is returned with null data, so a host can reserve its own capacity or report the skip.</summary>
    internal static IReadOnlyList<(string Path, long Length, byte[]? Data)> ReadTarMembers(Stream source, ArchiveReadOptions options,
        Func<string, long, bool> admit, CancellationToken token) {
        ArgumentNullException.ThrowIfNull(source);
        var limits = options.Limits();
        using Stream snapshot = Snapshot(source, limits, token);
        return ReadTarMembers(snapshot, limits, admit, token);
    }

    private static IReadOnlyList<(string Path, long Length, byte[]? Data)> ReadTarMembers(Stream source, ArchiveLimits limits,
        Func<string, long, bool>? admit, CancellationToken token) {
        using TarSource tar = TarSource.Open(source, limits, token);
        return ReadTarMembers(tar, limits, admit, token);
    }

    /// <summary>Reads a plain or compressed TAR, or a single Zstandard, xz or lzip file, with one metered decode. A single
    /// file is one member named <paramref name="singleName"/>, admitted as one entry and bounded like
    /// <see cref="XzArchive.Decompress"/>.</summary>
    internal static IReadOnlyList<(string Path, long Length, byte[]? Data)> ReadCompressedMembers(Stream source, ArchiveReadOptions options,
        string singleName, Func<string, long, bool> admit, CancellationToken token) {
        ArgumentNullException.ThrowIfNull(source);
        var limits = options.Limits();
        using Stream snapshot = Snapshot(source, limits, token);
        using TarSource content = TarSource.OpenContent(snapshot, limits, token);
        if (content.IsTar) return ReadTarMembers(content, limits, admit, token);
        if (!content.Compressed) throw new NotSupportedException("A TAR archive or a single compressed file is required.");
        long length = content.Stream.Length;
        bool entryLimit = limits.Entry <= limits.Expanded;
        ArchiveLimits.Check(length, Math.Min(entryLimit ? limits.Entry : limits.Expanded, int.MaxValue),
            entryLimit ? nameof(ArchiveReadOptions.MaxEntryBytes) : nameof(ArchiveReadOptions.MaxExpandedBytes));
        limits.Operation.AdmitEntries(1);
        bool selected = limits.Select(singleName);
        // The selection and admission callbacks can request cancellation; report it rather than an empty or skipped result.
        token.ThrowIfCancellationRequested();
        if (!selected) return Array.Empty<(string, long, byte[]?)>();
        limits.Operation.Select(length);
        bool admitted = admit(singleName, length);
        token.ThrowIfCancellationRequested();
        if (!admitted) return new[] { (singleName, length, (byte[]?)null) };
        var data = new byte[length];
        TarArchiveContent.ReadExactly(content.Stream, 0, data);
        token.ThrowIfCancellationRequested();
        return new[] { (singleName, length, (byte[]?)data) };
    }

    private static IReadOnlyList<(string Path, long Length, byte[]? Data)> ReadTarMembers(TarSource tar, ArchiveLimits limits,
        Func<string, long, bool>? admit, CancellationToken token) {
        var files = new List<(string Path, long Length, byte[]? Data)>();
        foreach (var (entry, path) in tar.SelectFiles(limits, token, rejectLinks: false).OrderBy(item => item.Path, StringComparer.Ordinal)) {
            ArchiveLimits.Check(entry.Length, Math.Min(limits.Entry, int.MaxValue), nameof(ArchiveReadOptions.MaxEntryBytes));
            if (admit != null && !admit(path, entry.Length)) { files.Add((path, entry.Length, null)); continue; }
            var data = new byte[entry.Length];
            TarArchiveContent.ReadExactly(tar.Stream, entry.DataOffset, data);
            files.Add((path, entry.Length, data));
        }
        token.ThrowIfCancellationRequested();
        return files;
    }

    /// <summary>Copies a readable stream from its current position to EOF into a seekable snapshot under the input limit.</summary>
    internal static Stream Snapshot(Stream source, ArchiveLimits limits, CancellationToken token, long? remainingInput = null) {
        if (!source.CanRead) throw new ArgumentException("A readable stream is required.", nameof(source));
        var snapshot = new ArchiveSpillStream();
        try {
            var buffer = new byte[81920];
            limits.Operation.AdmitInput(0);
            while (true) {
                token.ThrowIfCancellationRequested();
                long remaining = (remainingInput ?? limits.Input) - snapshot.Length;
                int read = source.Read(buffer, 0, remaining >= buffer.Length ? buffer.Length : (int)remaining + 1);
                // A read can request cancellation as it returns; nothing it delivered is charged or limited after that.
                token.ThrowIfCancellationRequested();
                if (read == 0) break;
                if (read > remaining) throw ArchiveLimits.Exceeded(nameof(ArchiveReadOptions.MaxInputBytes), limits.Input);
                limits.Operation.AdmitInput(read);
                snapshot.Write(buffer, 0, read);
            }
            snapshot.Position = 0;
            return snapshot;
        } catch { snapshot.Dispose(); throw; }
    }
}

/// <summary>A seekable, uncompressed TAR stream over a plain input or one compressed with gzip, Zstandard, xz or lzip.
/// Compressed input that holds something other than a TAR is a single compressed file.</summary>
internal sealed class TarSource : IDisposable {
    private readonly ArchiveSpillStream? _decompressed;
    private TarSource(Stream stream, ArchiveSpillStream? decompressed, bool isTar) { Stream = stream; _decompressed = decompressed; IsTar = isTar; }
    internal Stream Stream { get; }
    internal bool Compressed => _decompressed != null;
    /// <summary>Whether <see cref="Stream"/> is a TAR archive; otherwise it is the content of a single compressed file.</summary>
    internal bool IsTar { get; }

    /// <summary>Opens a seekable TAR positioned at its start, plain or compressed.</summary>
    internal static TarSource Open(Stream source, ArchiveLimits limits, CancellationToken token) {
        TarSource content = OpenContent(source, limits, token);
        if (content.IsTar) return content;
        bool compressed = content.Compressed;
        content.Dispose();
        throw new NotSupportedException(compressed ? "The compressed content is not a TAR archive."
            : "A TAR archive is required, plain or compressed with gzip, Zstandard, xz or lzip.");
    }

    /// <summary>Opens a seekable input positioned at its start. Compressed input is decompressed once into private staging,
    /// charged to <paramref name="limits"/> and bounded by MaxExpandedBytes plus 8 KiB of header, extended-header and
    /// padding allowance per permitted entry and 1 MiB for the end-of-archive record; the staged content is then
    /// classified as a TAR or a single file.</summary>
    internal static TarSource OpenContent(Stream source, ArchiveLimits limits, CancellationToken token) {
        source.Position = 0;
        var head = new byte[1024];
        int length = Fill(source, head);
        source.Position = 0;
        // A checksum-valid header wins over magic bytes, so a plain TAR whose first member is named LZIP-notes.txt stays a TAR.
        if (TarArchiveContent.IsHeader(head, length)) return new TarSource(source, null, isTar: true);
        StreamCodec codec = StreamCodecs.Detect(head, length);
        if (codec == StreamCodec.None) return new TarSource(source, null, ArchiveExtractor.LooksLikeTar(head, length));
        long cap = Saturating(Saturating(limits.Expanded, 8192L * limits.Entries), 1024L * 1024);
        var staged = new ArchiveSpillStream();
        try {
            // The content is classified as it is decoded, so a single file is held to its own limit before it can use the
            // TAR allowance.
            var classifier = new ClassifyingStream(staged, limits);
            StreamCodecs.Decompress(codec, source, classifier, cap, limits, nameof(ArchiveExtractionOptions.MaxExpandedBytes), selected: false, token);
            bool tar = classifier.Complete();
            staged.Position = 0;
            return new TarSource(staged, staged, tar);
        } catch { staged.Dispose(); throw; }
    }

    /// <summary>Classifies decoded content as it arrives and stages it. A checksum-valid first header makes a TAR; any other
    /// first block makes a single file, held to the smaller of MaxEntryBytes and MaxExpandedBytes. A zero first block is
    /// either an empty TAR or a single file, never a TAR with members, so its zeros are counted rather than staged until a
    /// nonzero byte makes it a file or the end shows an empty TAR: at least two whole zero blocks and nothing else.</summary>
    internal sealed class ClassifyingStream : Stream {
        private static readonly byte[] Zeros = new byte[81920];
        private readonly Stream _inner;
        private readonly long _limit;
        private readonly string _limitName;
        private readonly byte[] _head = new byte[512];
        private int _headLength;
        private long _zeros;
        private State _state;
        private long _written;

        private enum State { Head, Zeros, Tar, Single }

        internal ClassifyingStream(Stream inner, ArchiveLimits limits) {
            _inner = inner;
            bool entryLimit = limits.Entry <= limits.Expanded;
            _limit = entryLimit ? limits.Entry : limits.Expanded;
            _limitName = entryLimit ? nameof(ArchiveReadOptions.MaxEntryBytes) : nameof(ArchiveReadOptions.MaxExpandedBytes);
        }

        public override void Write(byte[] buffer, int offset, int count) {
            if (_state == State.Head) {
                int head = Math.Min(count, _head.Length - _headLength);
                Buffer.BlockCopy(buffer, offset, _head, _headLength, head);
                _headLength += head;
                offset += head;
                count -= head;
                if (_headLength < _head.Length) return;
                if (TarArchiveContent.IsHeader(_head, _headLength)) {
                    _state = State.Tar;
                    Stage(_head, 0, _headLength);
                } else if (TarArchiveContent.IsZeroBlock(_head)) {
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

        public override bool CanRead => false;
        public override bool CanSeek => false;
        public override bool CanWrite => true;
        public override long Length => _written;
        public override long Position { get => _written; set => throw new NotSupportedException(); }
        public override void Flush() => _inner.Flush();
        public override int Read(byte[] buffer, int offset, int count) => throw new NotSupportedException();
        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
        public override void SetLength(long value) => throw new NotSupportedException();
    }

    /// <summary>Validates every member path, then returns the selected regular files. Selected links and special files
    /// either fail (extraction) or are skipped (in-memory reads).</summary>
    internal List<(TarArchiveEntry Entry, string Path)> SelectFiles(ArchiveLimits limits, CancellationToken token, bool rejectLinks) {
        List<TarArchiveEntry> entries = TarArchiveContent.ReadDirectory(Stream, limits, token);
        var paths = new ArchivePaths(limits);
        var selected = new List<(TarArchiveEntry, string)>();
        long declared = 0;
        foreach (TarArchiveEntry entry in entries) {
            token.ThrowIfCancellationRequested();
            string? name = TarArchiveContent.RelativeName(entry.Name);
            if (name == null) {
                if (entry.Kind == ArchiveEntryKind.Directory) continue;
                throw new InvalidDataException("A TAR member has an empty name.");
            }
            if (entry.Kind == ArchiveEntryKind.Directory) { paths.AddDirectory(name); continue; }
            string path = paths.Add(name);
            if (!limits.Select(path)) continue;
            if (entry.Kind != ArchiveEntryKind.File) {
                if (rejectLinks) throw new InvalidDataException("TAR member '" + path + "' is a " + Describe(entry.Kind)
                    + "; extraction does not create links or special files. Exclude it with IncludeFile.");
                continue;
            }
            ArchiveLimits.Add(ref declared, entry.Length, limits.Expanded, nameof(ArchiveExtractionOptions.MaxExpandedBytes));
            selected.Add((entry, path));
        }
        foreach (var (entry, _) in selected) limits.Operation.ReserveRead(entry.Length, Compressed ? 0 : entry.Length, entry.Length);
        return selected;
    }

    private static string Describe(ArchiveEntryKind kind) => kind == ArchiveEntryKind.SymbolicLink ? "symbolic link"
        : kind == ArchiveEntryKind.HardLink ? "hard link" : "device or FIFO";

    private static long Saturating(long left, long right) => left > long.MaxValue - right ? long.MaxValue : left + right;

    private static int Fill(Stream source, byte[] buffer) => Fill(source, buffer, buffer.Length);

    private static int Fill(Stream source, byte[] buffer, int count) {
        int total = 0, read;
        while (total < count && (read = source.Read(buffer, total, count - total)) > 0) total += read;
        return total;
    }

    public void Dispose() => _decompressed?.Dispose();
}
