using System.IO.Compression;
using OfficeIMO.Core.Internal.OpenXml;

namespace OfficeIMO.Excel;

/// <summary>Writes the parts of a new package one after another; dispose writes the central directory.</summary>
/// <remarks>Package writers share this surface whether the bytes go through <see cref="ZipArchive"/> or through
/// the owned <c>ExcelZipWriter</c> on little-endian hosts, which handles <see cref="CompressionLevel.Fastest"/> with its own deflate encoder.</remarks>
internal abstract class ExcelPackageArchive : IDisposable {
    /// <summary>Creates a package over <paramref name="output"/>, using the owned writer where it is available.</summary>
    /// <param name="output">The destination; it is not disposed.</param>
    /// <param name="modified">A fixed entry timestamp, or <see langword="null"/> for the time the package is created.</param>
    internal static ExcelPackageArchive Create(Stream output, DateTime? modified = null) {
        if (BitConverter.IsLittleEndian) return new ExcelZipWriter(output, modified ?? DateTime.Now);
        return new PlatformArchive(output, modified);
    }

    /// <summary>Opens the next entry; dispose the returned stream before opening another.</summary>
    /// <param name="name">The entry name.</param>
    /// <param name="level">The compression level.</param>
    /// <param name="background">Lets a large <see cref="CompressionLevel.Fastest"/> entry compress on the thread pool
    /// while the caller keeps writing; the entry is complete when its stream is disposed.</param>
    internal abstract Stream OpenEntry(string name, CompressionLevel level, bool background = false);

    /// <summary>
    /// Writes <paramref name="bytes"/> first in an entry just opened with <see cref="CompressionLevel.Fastest"/>, so they
    /// can be rewritten with the same length after the entry completes. Returns false, writing nothing, when the
    /// destination cannot be rewritten.
    /// </summary>
    internal virtual bool TryWritePatchablePrefix(Stream entry, byte[] bytes, out object? prefix) {
        prefix = null;
        return false;
    }

    /// <summary>Rewrites a prefix written by <see cref="TryWritePatchablePrefix"/> before the package is completed.</summary>
    internal virtual void PatchPrefix(object prefix, byte[] bytes) => throw new NotSupportedException();

    internal void WriteEntry(string name, byte[] content, CompressionLevel level) =>
        WriteEntry(name, new ArraySegment<byte>(content), level);

    internal void WriteEntry(string name, ArraySegment<byte> content, CompressionLevel level) {
        using Stream entry = OpenEntry(name, level);
        entry.Write(content.Array!, content.Offset, content.Count);
    }

    internal void WriteEntry(string name, string content, CompressionLevel level) =>
        WriteEntry(name, new System.Text.UTF8Encoding(encoderShouldEmitUTF8Identifier: false).GetBytes(content), level);

    public abstract void Dispose();

    private sealed class PlatformArchive : ExcelPackageArchive {
        private readonly OfficeOpcStreamingArchive _archive;

        internal PlatformArchive(Stream output, DateTime? modified) {
            _archive = new OfficeOpcStreamingArchive(output, modified);
        }

        internal override Stream OpenEntry(string name, CompressionLevel level, bool background = false) =>
            _archive.OpenEntry(name, level);

        public override void Dispose() => _archive.Dispose();
    }
}
