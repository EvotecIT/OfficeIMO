using System.Globalization;
using System.Runtime.CompilerServices;
using System.Runtime.InteropServices;

namespace OfficeIMO.Reader;

/// <summary>
/// Shared input-size guard helpers for reader adapters.
/// </summary>
public static class ReaderInputLimits {
    private const long MaximumInMemorySnapshotBytes = 64L * 1024 * 1024;
    private const uint OwnerDirectoryMode = 0x1C0; // 0700

    internal static MemoryStream CreateSnapshotStream(int initialCapacity = 0) {
        return new ReaderSnapshotStream(initialCapacity);
    }

    internal static bool IsSnapshotStream(Stream stream) {
        return stream is ReaderSnapshotStream
            || stream is ReaderSnapshotFileStream
            || stream is FileStream && InPlaceFiles.TryGetValue(stream, out _);
    }

    private static readonly ConditionalWeakTable<Stream, object> InPlaceFiles = new();

    /// <summary>Lets a file that the host opened be read in place, without the copy that other streams get.</summary>
    internal static void ReadInPlace(FileStream file) => InPlaceFiles.Add(file, file.Name);

    /// <summary>
    /// Transfers the exact input window of an internal Reader snapshot to a trusted format adapter.
    /// The snapshot must not be written after a successful transfer.
    /// </summary>
    internal static bool TryGetOwnedSnapshotMemory(Stream stream, out ReadOnlyMemory<byte> bytes) {
        if (stream is ReaderSnapshotStream { IsExposed: false } snapshot
            && snapshot.TryGetBuffer(out ArraySegment<byte> segment)) {
            bytes = segment.AsMemory();
            return true;
        }

        bytes = default;
        return false;
    }

    /// <summary>
    /// Enforces <paramref name="maxBytes"/> against file length when available.
    /// </summary>
    public static void EnforceFileSize(string path, long? maxBytes) {
        ArgumentNullException.ThrowIfNull(path);
        if (!maxBytes.HasValue) return;

        try {
            var fi = new FileInfo(path);
            if (fi.Length > maxBytes.Value) {
                throw ReaderLimit.Document("MaxInputBytes", maxBytes.Value,
                    $"Input exceeds MaxInputBytes ({fi.Length.ToString(CultureInfo.InvariantCulture)} > {maxBytes.Value.ToString(CultureInfo.InvariantCulture)}).");
            }
        } catch (IOException) {
            throw;
        } catch {
            // If file metadata cannot be read, do not block reads.
        }
    }

    /// <summary>
    /// Enforces <paramref name="maxBytes"/> against stream length when seekable.
    /// </summary>
    public static void EnforceSeekableStreamSize(Stream stream, long? maxBytes) {
        ArgumentNullException.ThrowIfNull(stream);
        if (!maxBytes.HasValue) return;
        if (!stream.CanSeek) return;

        try {
            if (stream.Length > maxBytes.Value) {
                throw ReaderLimit.Document("MaxInputBytes", maxBytes.Value,
                    $"Input exceeds MaxInputBytes ({stream.Length.ToString(CultureInfo.InvariantCulture)} > {maxBytes.Value.ToString(CultureInfo.InvariantCulture)}).");
            }
        } catch (NotSupportedException) {
            // ignore
        }
    }

    internal static void EnforceFileSize(
        string path,
        long? maxBytes,
        ReaderInputLimitProbe? inputLimitProbe,
        CancellationToken cancellationToken) {
        if (inputLimitProbe == null) {
            EnforceFileSize(path, maxBytes);
            return;
        }

        cancellationToken.ThrowIfCancellationRequested();
        using var stream = new FileStream(
            path,
            FileMode.Open,
            FileAccess.Read,
            FileShare.ReadWrite | FileShare.Delete,
            4096,
            FileOptions.SequentialScan);
        EnforceSeekableStreamSize(stream, maxBytes, inputLimitProbe, cancellationToken);
    }

    internal static void EnforceSeekableStreamSize(
        Stream stream,
        long? maxBytes,
        ReaderInputLimitProbe? inputLimitProbe,
        CancellationToken cancellationToken) {
        if (inputLimitProbe == null || !stream.CanSeek) {
            EnforceSeekableStreamSize(stream, maxBytes);
            return;
        }

        long originalPosition = stream.Position;
        try {
            stream.Position = 0;
            maxBytes = ResolveProbedMaxInputBytes(stream, maxBytes, inputLimitProbe, cancellationToken);
            EnforceSeekableStreamSize(stream, maxBytes);
        } finally {
            stream.Position = originalPosition;
        }
    }

    /// <summary>
    /// Creates a seekable snapshot for parsers that require rewind/index operations.
    /// Seekable inputs are read from the beginning and restored to their original position.
    /// Non-seekable inputs are read from their current forward position.
    /// </summary>
    public static Stream EnsureSeekableReadStream(Stream stream, long? maxInputBytes, out bool ownsStream, CancellationToken cancellationToken = default) =>
        MarkSnapshotExposed(EnsureSeekableReadStream(
            stream, maxInputBytes, inputLimitProbe: null, cancellationToken, out ownsStream));

    internal static Stream EnsureSeekableReadStream(Stream stream, long? maxInputBytes, ReaderInputLimitProbe? inputLimitProbe,
        CancellationToken cancellationToken, out bool ownsStream) {
        ArgumentNullException.ThrowIfNull(stream);
        if (!stream.CanRead) throw new ArgumentException("Stream must be readable.", nameof(stream));

        if (IsSnapshotStream(stream)) {
            long snapshotOriginalPosition = stream.Position;
            try {
                stream.Position = 0;
                maxInputBytes = ResolveProbedMaxInputBytes(stream, maxInputBytes, inputLimitProbe, cancellationToken);
                EnforceSeekableStreamSize(stream, maxInputBytes);
                stream.Position = 0;
            } catch {
                stream.Position = snapshotOriginalPosition;
                throw;
            }
            ownsStream = false;
            return stream;
        }

        bool restorePosition = stream.CanSeek;
        long originalPosition = 0;
        long? knownLength = null;
        if (restorePosition) {
            originalPosition = stream.Position;
            try {
                stream.Position = 0;
                maxInputBytes = ResolveProbedMaxInputBytes(stream, maxInputBytes, inputLimitProbe, cancellationToken);
                EnforceSeekableStreamSize(stream, maxInputBytes);
                stream.Position = 0;
                knownLength = GetSeekableLength(stream);
            } catch {
                stream.Position = originalPosition;
                throw;
            }
        }

        Stream buffer = CreateBoundedSnapshotBuffer(maxInputBytes, knownLength);
        try {
            var chunk = new byte[CopyChunkLength(knownLength)];
            long totalBytes = 0;
            if (inputLimitProbe != null) {
                var prefix = new byte[inputLimitProbe.PrefixLength];
                int prefixLength = 0;
                while (prefixLength < prefix.Length) {
                    cancellationToken.ThrowIfCancellationRequested();
                    int requested = GetNextReadSize(prefix.Length - prefixLength, totalBytes, maxInputBytes);
                    int read = stream.Read(prefix, prefixLength, requested);
                    if (read <= 0) break;
                    totalBytes += read;
                    ThrowIfInputExceeds(totalBytes, maxInputBytes);
                    buffer.Write(prefix, prefixLength, read);
                    prefixLength += read;
                }

                maxInputBytes = CombineMaxInputBytes(maxInputBytes,
                    inputLimitProbe.ResolveMaxInputBytes(new ReadOnlyMemory<byte>(prefix, 0, prefixLength)));
                ThrowIfInputExceeds(totalBytes, maxInputBytes);
            }

            while (true) {
                cancellationToken.ThrowIfCancellationRequested();
                int requested = GetNextReadSize(chunk.Length, totalBytes, maxInputBytes);
                int read = stream.Read(chunk, 0, requested);
                if (read <= 0) break;
                totalBytes += read;
                ThrowIfInputExceeds(totalBytes, maxInputBytes);
                buffer.Write(chunk, 0, read);
            }
            buffer.Position = 0;
        } catch {
            buffer.Dispose();
            throw;
        } finally {
            try {
                if (restorePosition) stream.Position = originalPosition;
            } catch {
                buffer.Dispose();
                throw;
            }
        }

        ownsStream = true;
        return buffer;
    }

    // A known, shorter length needs a copy buffer only one byte longer, enough to read to the end and see it.
    private static int CopyChunkLength(long? knownLength) =>
        knownLength.HasValue && knownLength.Value < 64 * 1024 ? (int)knownLength.Value + 1 : 64 * 1024;

    /// <summary>
    /// Asynchronously creates a seekable stream snapshot for parsers that require rewind/index operations.
    /// Seekable inputs are read from the beginning and restored to their original position. Non-seekable inputs
    /// are read from their current forward position. The returned snapshot must be disposed by the caller.
    /// </summary>
    public static async Task<Stream> EnsureSeekableReadStreamAsync(
        Stream stream,
        long? maxInputBytes,
        CancellationToken cancellationToken = default) =>
        MarkSnapshotExposed(await EnsureSeekableReadStreamAsync(
            stream, maxInputBytes, inputLimitProbe: null, cancellationToken).ConfigureAwait(false));

    internal static async Task<Stream> EnsureSeekableReadStreamAsync(
        Stream stream,
        long? maxInputBytes,
        ReaderInputLimitProbe? inputLimitProbe,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(stream);
        if (!stream.CanRead) throw new ArgumentException("Stream must be readable.", nameof(stream));

        cancellationToken.ThrowIfCancellationRequested();
        if (IsSnapshotStream(stream)) {
            long snapshotOriginalPosition = stream.Position;
            try {
                stream.Position = 0;
                maxInputBytes = await ResolveProbedMaxInputBytesAsync(stream, maxInputBytes, inputLimitProbe, cancellationToken).ConfigureAwait(false);
                EnforceSeekableStreamSize(stream, maxInputBytes);
                stream.Position = 0;
            } catch {
                stream.Position = snapshotOriginalPosition;
                throw;
            }
            return stream;
        }

        bool restorePosition = stream.CanSeek;
        long originalPosition = 0;
        long? knownLength = null;
        if (restorePosition) {
            originalPosition = stream.Position;
            try {
                stream.Position = 0;
                maxInputBytes = await ResolveProbedMaxInputBytesAsync(stream, maxInputBytes, inputLimitProbe, cancellationToken).ConfigureAwait(false);
                EnforceSeekableStreamSize(stream, maxInputBytes);
                stream.Position = 0;
                knownLength = GetSeekableLength(stream);
            } catch {
                stream.Position = originalPosition;
                throw;
            }
        }

        Stream buffer = CreateBoundedSnapshotBuffer(maxInputBytes, knownLength);
        try {
            var chunk = new byte[CopyChunkLength(knownLength)];
            long totalBytes = 0;
            if (inputLimitProbe != null) {
                var prefix = new byte[inputLimitProbe.PrefixLength];
                int prefixLength = 0;
                while (prefixLength < prefix.Length) {
                    int requested = GetNextReadSize(prefix.Length - prefixLength, totalBytes, maxInputBytes);
                    int read = await stream.ReadAsync(prefix, prefixLength, requested, cancellationToken).ConfigureAwait(false);
                    if (read <= 0) break;
                    totalBytes += read;
                    ThrowIfInputExceeds(totalBytes, maxInputBytes);
                    await buffer.WriteAsync(prefix, prefixLength, read, cancellationToken).ConfigureAwait(false);
                    prefixLength += read;
                }

                maxInputBytes = CombineMaxInputBytes(maxInputBytes,
                    inputLimitProbe.ResolveMaxInputBytes(new ReadOnlyMemory<byte>(prefix, 0, prefixLength)));
                ThrowIfInputExceeds(totalBytes, maxInputBytes);
            }

            while (true) {
                int requested = GetNextReadSize(chunk.Length, totalBytes, maxInputBytes);
                int read = await stream.ReadAsync(chunk, 0, requested, cancellationToken).ConfigureAwait(false);
                if (read <= 0) break;
                totalBytes += read;
                ThrowIfInputExceeds(totalBytes, maxInputBytes);
                await buffer.WriteAsync(chunk, 0, read, cancellationToken).ConfigureAwait(false);
            }
            buffer.Position = 0;
        } catch {
            buffer.Dispose();
            throw;
        } finally {
            try {
                if (restorePosition) stream.Position = originalPosition;
            } catch {
                buffer.Dispose();
                throw;
            }
        }

        return buffer;
    }

    private static long? ResolveProbedMaxInputBytes(Stream stream, long? maxInputBytes,
        ReaderInputLimitProbe? inputLimitProbe, CancellationToken cancellationToken) {
        if (inputLimitProbe == null) return maxInputBytes;
        var prefix = new byte[inputLimitProbe.PrefixLength];
        int total = 0;
        while (total < prefix.Length) {
            cancellationToken.ThrowIfCancellationRequested();
            int read = stream.Read(prefix, total, prefix.Length - total);
            if (read <= 0) break;
            total += read;
        }
        stream.Position = 0;
        return CombineMaxInputBytes(maxInputBytes,
            inputLimitProbe.ResolveMaxInputBytes(new ReadOnlyMemory<byte>(prefix, 0, total)));
    }

    private static async Task<long?> ResolveProbedMaxInputBytesAsync(Stream stream, long? maxInputBytes,
        ReaderInputLimitProbe? inputLimitProbe, CancellationToken cancellationToken) {
        if (inputLimitProbe == null) return maxInputBytes;
        var prefix = new byte[inputLimitProbe.PrefixLength];
        int total = 0;
        while (total < prefix.Length) {
            int read = await stream.ReadAsync(prefix, total, prefix.Length - total, cancellationToken).ConfigureAwait(false);
            if (read <= 0) break;
            total += read;
        }
        stream.Position = 0;
        return CombineMaxInputBytes(maxInputBytes,
            inputLimitProbe.ResolveMaxInputBytes(new ReadOnlyMemory<byte>(prefix, 0, total)));
    }

    private static long? CombineMaxInputBytes(long? configured, long? probed) {
        if (probed.HasValue && probed.Value < 1) throw new InvalidOperationException("An input-limit prefix resolver returned a value below 1.");
        return configured.HasValue && probed.HasValue ? Math.Min(configured.Value, probed.Value) : configured ?? probed;
    }

    private static int GetNextReadSize(int preferredSize, long totalBytes, long? maxInputBytes) {
        if (!maxInputBytes.HasValue) return preferredSize;
        long remaining = maxInputBytes.Value - totalBytes;
        if (remaining < 0) ThrowIfInputExceeds(totalBytes, maxInputBytes);
        return remaining >= preferredSize ? preferredSize : checked((int)remaining + 1);
    }

    private static void ThrowIfInputExceeds(long totalBytes, long? maxInputBytes) {
        if (!maxInputBytes.HasValue || totalBytes <= maxInputBytes.Value) return;
        throw ReaderLimit.Document("MaxInputBytes", maxInputBytes.Value,
            $"Input exceeds MaxInputBytes ({totalBytes.ToString(CultureInfo.InvariantCulture)} > {maxInputBytes.Value.ToString(CultureInfo.InvariantCulture)}).");
    }

    private static Stream CreateBoundedSnapshotBuffer(long? maxInputBytes, long? knownLength) {
        // A seekable source states its size up front, so a small input is copied in memory
        // at its exact length instead of being spooled through a private temporary file.
        if (knownLength is long length && length <= MaximumInMemorySnapshotBytes) {
            return new ReaderSnapshotStream((int)length);
        }

        if (maxInputBytes.HasValue
            && maxInputBytes.Value <= MaximumInMemorySnapshotBytes) {
            return new ReaderSnapshotStream(0);
        }

        return CreatePrivateSnapshotFileStream();
    }

    private static long? GetSeekableLength(Stream stream) {
        try {
            return stream.Length;
        } catch (NotSupportedException) {
            return null;
        }
    }

    private static Stream CreatePrivateSnapshotFileStream() {
        string directory = Path.Combine(Path.GetTempPath(),
            "officeimo-reader-" + Guid.NewGuid().ToString("N"));
        if (RuntimeInformation.IsOSPlatform(OSPlatform.Windows)) {
            Directory.CreateDirectory(directory);
        } else if (CreateDirectoryUnix(directory, OwnerDirectoryMode) != 0) {
            throw new IOException(
                "Unable to create the private Reader snapshot directory (OS error " +
                Marshal.GetLastWin32Error().ToString(CultureInfo.InvariantCulture) + ").");
        }
        try {
            string path = Path.Combine(directory, "snapshot.tmp");
            return new ReaderSnapshotFileStream(path, directory);
        } catch {
            TryDeleteSnapshotDirectory(directory);
            throw;
        }
    }

    private static void TryDeleteSnapshotDirectory(string directory) {
        try {
            Directory.Delete(directory, recursive: true);
        } catch (IOException) {
            // DeleteOnClose remains the primary cleanup; directory removal is best effort.
        } catch (UnauthorizedAccessException) {
            // DeleteOnClose remains the primary cleanup; directory removal is best effort.
        }
    }

    internal static Stream MarkSnapshotExposed(Stream snapshot) {
        if (snapshot is ReaderSnapshotStream memory) memory.IsExposed = true;
        return snapshot;
    }

    private sealed class ReaderSnapshotStream : MemoryStream {
        internal bool IsExposed { get; set; }

        internal ReaderSnapshotStream(int initialCapacity) : base(initialCapacity) {
        }
    }

    private sealed class ReaderSnapshotFileStream : FileStream {
        private readonly string _directory;

        internal ReaderSnapshotFileStream(string path, string directory) : base(path,
            FileMode.CreateNew, FileAccess.ReadWrite, FileShare.None,
            64 * 1024,
            FileOptions.DeleteOnClose | FileOptions.SequentialScan) {
            _directory = directory;
        }

        protected override void Dispose(bool disposing) {
            try {
                base.Dispose(disposing);
            } finally {
                if (disposing) TryDeleteSnapshotDirectory(_directory);
            }
        }

#if NET6_0_OR_GREATER
        public override async ValueTask DisposeAsync() {
            try {
                await base.DisposeAsync().ConfigureAwait(false);
            } finally {
                TryDeleteSnapshotDirectory(_directory);
            }
        }
#endif
    }

    [DllImport("libc", EntryPoint = "mkdir", SetLastError = true)]
    private static extern int CreateDirectoryUnix(string path, uint mode);
}
