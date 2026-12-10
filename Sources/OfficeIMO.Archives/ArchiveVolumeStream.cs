using System.Globalization;
using OfficeIMO.Internal;

namespace OfficeIMO.Archives;

/// <summary>A sequential byte view of already ordered split volumes: byte slices of one archive, or the parts of a 7z
/// volume set. Snapshotting owns any seekable backing.</summary>
internal sealed class ArchiveVolumeStream : Stream {
    private const int MaximumVolumes = 999;
    private readonly IEnumerator<Stream> _volumes;
    private readonly bool _ownsVolumes;
    private readonly CancellationToken _token;
    private Stream? _current;
    private bool _finished;
    private bool _disposed;

    internal int VolumeCount { get; private set; }

    private ArchiveVolumeStream(IEnumerable<Stream> volumes, bool ownsVolumes, CancellationToken token) {
        _volumes = volumes.GetEnumerator();
        _ownsVolumes = ownsVolumes;
        _token = token;
    }

    internal static ArchiveVolumeStream Open(IReadOnlyList<Stream> volumes, CancellationToken token) {
        ArgumentNullException.ThrowIfNull(volumes);
        if (volumes.Count == 0) throw new ArgumentException("Supply at least one volume.", nameof(volumes));
        ArchiveLimits.Check(volumes.Count, MaximumVolumes, "MaxVolumeCount");
        var ordered = new Stream[volumes.Count];
        for (int i = 0; i < ordered.Length; i++) {
            Stream source = volumes[i];
            if (source == null || !source.CanRead) throw new ArgumentException("Every volume must be readable.", nameof(volumes));
            ordered[i] = source;
        }
        return new ArchiveVolumeStream(ordered, ownsVolumes: false, token);
    }

    /// <summary>Whether a path names the first of a numbered byte-split set, such as <c>backup.tar.gz.001</c>.</summary>
    internal static bool IsNumberedStart(string path) => path.EndsWith(".001", StringComparison.OrdinalIgnoreCase)
        && path.Length > 4 && path[path.Length - 5] != Path.DirectorySeparatorChar && path[path.Length - 5] != '/';

    /// <summary>The set's file name without its numeric suffix, which still says what a name-only format is.</summary>
    internal static string NumberedSourceName(string firstVolumePath) {
        string name = Path.GetFileName(firstVolumePath);
        return name.Substring(0, name.Length - 4);
    }

    /// <summary>Opens a numbered byte-split set from its .001 path and the consecutively numbered siblings that follow.
    /// The first missing suffix ends discovery.</summary>
    internal static ArchiveVolumeStream Open(string firstVolumePath, CancellationToken token) {
        ArgumentException.ThrowIfNullOrWhiteSpace(firstVolumePath);
        if (!IsNumberedStart(firstVolumePath)) throw new ArgumentException("Supply the .001 path.", nameof(firstVolumePath));
        return new ArchiveVolumeStream(OpenPaths(Path.GetFullPath(firstVolumePath)), ownsVolumes: true, token);
    }

    internal static ArchiveVolumeStream Open(IReadOnlyList<string> volumePaths, CancellationToken token) {
        ArgumentNullException.ThrowIfNull(volumePaths);
        if (volumePaths.Count == 0) throw new ArgumentException("Supply at least one volume.", nameof(volumePaths));
        ArchiveLimits.Check(volumePaths.Count, MaximumVolumes, "MaxVolumeCount");
        string[] paths = volumePaths.ToArray();
        foreach (string path in paths) ArgumentException.ThrowIfNullOrWhiteSpace(path);
        return new ArchiveVolumeStream(paths.Select(path => (Stream)new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read)),
            ownsVolumes: true, token);
    }

    private static IEnumerable<Stream> OpenPaths(string firstPath) {
        string directory = OfficePathIdentity.ResolvePhysicalPath(Path.GetDirectoryName(firstPath)!);
        firstPath = Path.Combine(directory, Path.GetFileName(firstPath));
        using var directoryIdentity = OfficePathIdentity.OpenDirectoryForIdentity(directory, out string physicalRoot);
        yield return new FileStream(firstPath, FileMode.Open, FileAccess.Read, FileShare.Read);
        string prefix = firstPath.Substring(0, firstPath.Length - 3);
        for (int ordinal = 2; ordinal <= MaximumVolumes; ordinal++) {
            string path = prefix + ordinal.ToString("D3", CultureInfo.InvariantCulture);
            OfficePathIdentity.EnsurePathMatchesOpenedDirectory(directory, directoryIdentity);
            if (!TryFindSibling(path)) yield break;
            yield return OfficePathIdentity.OpenRegularFileForRead(path, physicalRoot, 65536);
        }
        OfficePathIdentity.EnsurePathMatchesOpenedDirectory(directory, directoryIdentity);
        if (TryFindSibling(prefix + "1000")) throw ArchiveLimits.Exceeded("MaxVolumeCount", MaximumVolumes);
    }

    private static bool TryFindSibling(string path) {
        FileAttributes attributes;
        try { attributes = File.GetAttributes(path); }
        catch (FileNotFoundException) { return false; }
        catch (DirectoryNotFoundException) { return false; }
        if ((attributes & (FileAttributes.Directory | FileAttributes.ReparsePoint)) != 0)
            throw new IOException("A discovered 7z volume must be a regular file: " + path);
        return true;
    }

    public override bool CanRead => !_disposed;
    public override bool CanSeek => false;
    public override bool CanWrite => false;
    public override long Length => throw new NotSupportedException();
    public override long Position { get => throw new NotSupportedException(); set => throw new NotSupportedException(); }

    public override int Read(byte[] buffer, int offset, int count) {
        if (_disposed) throw new ObjectDisposedException(nameof(ArchiveVolumeStream));
        ArgumentNullException.ThrowIfNull(buffer);
        if (offset < 0 || count < 0 || offset > buffer.Length - count) throw new ArgumentOutOfRangeException(nameof(offset));
        if (count == 0 || _finished) return 0;
        while (true) {
            _token.ThrowIfCancellationRequested();
            if (_current == null) {
                if (!_volumes.MoveNext()) {
                    _finished = true;
                    return 0;
                }
                _current = _volumes.Current;
                VolumeCount++;
            }
            int read = _current.Read(buffer, offset, count);
            if (read != 0) return read;
            CloseCurrent();
        }
    }

    private void CloseCurrent() {
        Stream? source = _current;
        _current = null;
        if (_ownsVolumes) source?.Dispose();
    }

    protected override void Dispose(bool disposing) {
        if (disposing && !_disposed) {
            _disposed = true;
            try { CloseCurrent(); }
            finally { _volumes.Dispose(); }
        }
        base.Dispose(disposing);
    }

    public override void Flush() { }
    public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
    public override void SetLength(long value) => throw new NotSupportedException();
    public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();
}
