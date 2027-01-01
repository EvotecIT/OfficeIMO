using System.Runtime.InteropServices;

namespace OfficeIMO.Reader;

/// <summary>The identity, hash, size and time of the content a read came from, as its chunks carry them.</summary>
/// <remarks>People store these values to ingest only what changed, so the same file must keep the same values.</remarks>
internal class ReaderSource {
    private bool _isFile;

    internal ReaderSource() { }

    protected ReaderSource(ReaderSource source) {
        Path = source.Path;
        SourceId = source.SourceId;
        SourceHash = source.SourceHash;
        LastWriteUtc = source.LastWriteUtc;
        Length = source.Length;
        _isFile = source._isFile;
    }

    internal string Path { get; set; } = string.Empty;
    internal string SourceId { get; set; } = string.Empty;
    internal string? SourceHash { get; set; }
    internal DateTime? LastWriteUtc { get; set; }
    internal long? Length { get; set; }
    /// <summary>What the first chunk says about how the content was read, such as a guessed encoding.</summary>
    internal string? Warning { get; set; }

    /// <summary>Describes a file. Its size, time and hash are best effort. <paramref name="reuseHash"/> takes the hash
    /// that this read already computed for the path; <paramref name="open"/> replaces how the file is opened for hashing.</summary>
    internal static ReaderSource FromPath(string path, bool computeHash, CancellationToken cancellationToken,
        bool reuseHash = true, Func<string, FileStream>? open = null) {
        cancellationToken.ThrowIfCancellationRequested();
        var source = new ReaderSource { Path = path, SourceId = IdForPath(path), _isFile = true };
        try {
            var info = new FileInfo(path);
            if (info.Exists) {
                source.LastWriteUtc = info.LastWriteTimeUtc;
                source.Length = info.Length;
            }
        } catch {
            // Source metadata is best effort.
        }
        if (!computeHash) return source;
        source.SourceHash = reuseHash ? ReaderReadScope.KnownHash(path) : null;
        if (source.SourceHash != null) return source;
        try {
            using FileStream stream = open?.Invoke(path)
                ?? new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete);
            source.SourceHash = OfficeDocumentAssetHash.ComputeSha256Hex(stream, cancellationToken);
        } catch (Exception error) when (error is not OperationCanceledException) {
            // Source metadata is best effort.
        }
        ReaderReadScope.RememberHash(path, source.SourceHash);
        return source;
    }

    internal static async Task<ReaderSource> FromPathAsync(string path, bool computeHash, CancellationToken cancellationToken) {
        ReaderSource source = FromPath(path, computeHash: false, cancellationToken);
        if (!computeHash) return source;
        try {
            using FileStream stream = DocumentReaderEngine.OpenAsyncReadStream(path);
            source.SourceHash = await HashStreamAsync(stream, cancellationToken).ConfigureAwait(false);
        } catch (Exception error) when (error is not OperationCanceledException) {
            // Source metadata is best effort.
        }
        ReaderReadScope.RememberHash(path, source.SourceHash);
        return source;
    }

    /// <summary>Describes content known by a name only. The name of a file that the host opened for this read stands for
    /// that file, so the result is the one reading its path gives.</summary>
    internal static ReaderSource FromName(string? sourceName, string fallback, ReaderOptions? options = null) {
        string name = DocumentReaderEngine.NormalizeLogicalSourceName(sourceName, fallback, options?.LocalPath);
        return options?.LocalPath == name
            ? FromPath(name, computeHash: false, CancellationToken.None)
            : new ReaderSource { Path = name, SourceId = IdForName(name) };
    }

    internal static ReaderSource FromStream(Stream stream, string? sourceName, string fallback, ReaderOptions? options, bool computeHash,
        CancellationToken cancellationToken, bool reuseHash = true) {
        ReaderSource source = FromName(sourceName, fallback, options);
        source.Measure(stream, computeHash, cancellationToken, reuseHash: reuseHash);
        return source;
    }

    internal static async Task<ReaderSource> FromStreamAsync(Stream stream, string? sourceName, string fallback, ReaderOptions? options,
        bool computeHash, CancellationToken cancellationToken) {
        ReaderSource source = FromStream(stream, sourceName, fallback, options, computeHash: false, cancellationToken);
        if (!computeHash) return source;
        source.SourceHash = await HashStreamAsync(stream, cancellationToken).ConfigureAwait(false);
        ReaderReadScope.RememberHash(stream, source.SourceHash);
        return source;
    }

    /// <summary>Takes the size and, when it is missing, the hash from the content after <paramref name="start"/>.
    /// The stream keeps its position.</summary>
    internal void Measure(Stream stream, bool computeHash, CancellationToken cancellationToken, long start = 0, bool reuseHash = true) {
        cancellationToken.ThrowIfCancellationRequested();
        try {
            if (stream.CanSeek) Length = Math.Max(0, stream.Length - start);
        } catch {
            // Source metadata is best effort.
        }
        if (!computeHash || SourceHash != null) return;
        if (reuseHash && start == 0) SourceHash = ReaderReadScope.KnownHash(stream);
        if (SourceHash != null) return;
        SourceHash = HashStream(stream, start, cancellationToken);
        if (start == 0) ReaderReadScope.RememberHash(stream, SourceHash);
    }

    /// <summary>Describes the file or name as a container, whose members are named <c>path::member</c>.</summary>
    internal ReaderSource AsContainer() {
        if (_isFile) Path = ContainerPath(Path);
        SourceId = IdForMember(Path);
        return this;
    }

    /// <summary>Fills in what the chunk does not say about its source yet, then its token estimate and hash.</summary>
    internal ReaderChunk Enrich(ReaderChunk chunk, bool computeHashes) {
        ArgumentNullException.ThrowIfNull(chunk);
        ReaderReadScope.Current?.Budget?.AddChunk(chunk);
        chunk.Location ??= new ReaderLocation();
        chunk.Location.Path ??= Path;
        chunk.SourceId ??= SourceId;
        chunk.SourceHash ??= SourceHash;
        chunk.SourceLastWriteUtc ??= LastWriteUtc;
        chunk.SourceLength ??= Length;
        chunk.TokenEstimate ??= EstimateTokens(chunk.Markdown ?? chunk.Text);
        if (computeHashes && string.IsNullOrWhiteSpace(chunk.ChunkHash)) chunk.ChunkHash = DocumentReaderEngine.ComputeChunkHash(chunk);
        return chunk;
    }

    internal OfficeDocumentSource ToDocumentSource() => new() {
        Path = Path, SourceId = SourceId, SourceHash = SourceHash, LastWriteUtc = LastWriteUtc, Length = Length
    };

    internal static string IdForPath(string path) {
        if (string.IsNullOrWhiteSpace(path)) return IdForName(string.Empty);
        return IdForName(FullPath(path).Replace('\\', '/'));
    }

    /// <summary>The identity of a file name or path as given. Windows file names ignore case, so there the identity does too.</summary>
    internal static string IdForName(string name) =>
        IdForKey(IgnoresCase ? name.ToLowerInvariant() : name);

    /// <summary>The identity of a member, <c>container::member</c>. Two members can differ by case only, on any system.</summary>
    internal static string IdForMember(string memberPath) {
        int separator = IgnoresCase ? memberPath.IndexOf("::", StringComparison.Ordinal) : -1;
        return separator < 0 ? IdForName(memberPath)
            : IdForKey(memberPath.Substring(0, separator).ToLowerInvariant() + memberPath.Substring(separator));
    }

    /// <summary>The identity of a key that is not a file name, such as a web address. It is the same on every system.</summary>
    internal static string IdForKey(string key) {
        return "src:" + OfficeDocumentAssetHash.ComputeSha256Hex(key);
    }

    /// <summary>The path that prefixes the members of a container file: full, with links resolved and forward slashes.</summary>
    private static string ContainerPath(string path) =>
        string.IsNullOrWhiteSpace(path) ? string.Empty : ResolveLinks(FullPath(path)).Replace('\\', '/');

    internal static int EstimateTokens(string? text) => string.IsNullOrEmpty(text) ? 0 : (int)(((long)text!.Length + 3) / 4);

    private static bool IgnoresCase => System.IO.Path.DirectorySeparatorChar == '\\';

    private static string FullPath(string path) {
        try { return System.IO.Path.GetFullPath(path); } catch { return path; }
    }

    private static string? HashStream(Stream stream, long start, CancellationToken cancellationToken) {
        if (!stream.CanSeek) return null;
        long position;
        try { position = stream.Position; } catch { return null; }
        try {
            stream.Position = start;
            return OfficeDocumentAssetHash.ComputeSha256Hex(stream, cancellationToken);
        } catch (Exception error) when (error is not OperationCanceledException) {
            return null;
        } finally {
            try { stream.Position = position; } catch { }
        }
    }

    private static async Task<string?> HashStreamAsync(Stream stream, CancellationToken cancellationToken) {
        if (!stream.CanSeek) return null;
        long position;
        try { position = stream.Position; } catch { return null; }
        try {
            stream.Position = 0;
            return await OfficeDocumentAssetHash.ComputeSha256HexAsync(stream, cancellationToken).ConfigureAwait(false);
        } catch (Exception error) when (error is not OperationCanceledException) {
            return null;
        } finally {
            try { stream.Position = position; } catch { }
        }
    }

    private static string ResolveLinks(string fullPath) {
        if (IgnoresCase) return fullPath;
        IntPtr resolved = IntPtr.Zero;
        try {
            resolved = RealPath(fullPath, IntPtr.Zero);
            string? path = resolved == IntPtr.Zero ? null : Marshal.PtrToStringAnsi(resolved);
            return string.IsNullOrWhiteSpace(path) ? fullPath : path!;
        } catch {
            return fullPath;
        } finally {
            if (resolved != IntPtr.Zero) Free(resolved);
        }
    }

    [DllImport("libc", EntryPoint = "realpath", CharSet = CharSet.Ansi)]
    private static extern IntPtr RealPath(string path, IntPtr buffer);

    [DllImport("libc", EntryPoint = "free")]
    private static extern void Free(IntPtr pointer);
}
