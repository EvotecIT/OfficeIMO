using System.Security.Cryptography;
using OfficeIMO.Archives.Compression;
using OfficeIMO.Archives.LinuxPackages;
using OfficeIMO.Core.Internal;

namespace OfficeIMO.Archives.Xar;

/// <summary>Decodes heap data and checks its size and checksums.</summary>
internal static class XarMemberReader {
    private const string DeclaredLength = "XarMemberDeclaredLength";
    private const int ZlibOverhead = 6;
    private static readonly byte[] XzMagic = { 0xfd, (byte)'7', (byte)'z', (byte)'X', (byte)'Z', 0 };

    /// <summary>Copies one member. The caller has charged its stored and decoded size to <paramref name="budget"/>'s owner.</summary>
    internal static void Copy(PackageArchiveIndex archive, XarData data, Stream destination, ArchiveLimits limits, ArchiveBlockBudget budget,
        CancellationToken token) {
        if (data.Compression == ArchiveCompression.Unknown) throw new NotSupportedException("The XAR member encoding is not supported.");
        bool stored = data.Compression == ArchiveCompression.Stored;
        if (!stored && data.Archived != null) CheckStoredBytes(archive, data, token);
        using var output = new Output(destination, data, stored);
        try {
            if (data.Compression == ArchiveCompression.Deflate) {
                using Stream inflater = OpenZlib(archive, data.Offset, data.PackedSize, data.Size, token);
                Pump(inflater, output, token);
            } else {
                using Stream window = archive.OpenWindow(data.Offset, data.PackedSize, token);
                switch (data.Compression) {
                    case ArchiveCompression.Stored: Pump(window, output, token); break;
                    case ArchiveCompression.BZip2:
                        BZip2Decoder.Decode(window, output.Write, data.Size, DeclaredLength, budget, token, allowConcatenated: true);
                        break;
                    default:
                        // The LZMA encoding was written with both containers of the same library.
                        if (StartsWithXz(window)) XzDecoder.Decode(window, output,
                            new CompressedStreamSettings(data.Size, DeclaredLength, limits.Window, budget, null, token));
                        else LzmaMemberDecoder.DecodeAlone(window, output, limits, budget, token, data.Size, DeclaredLength);
                        break;
                }
                if (window.Position != window.Length) throw WrongLength(data);
            }
        } catch (OfficeLimitExceededException error) when (error.LimitName == DeclaredLength) {
            throw WrongLength(data);
        }
        output.Complete();
    }

    /// <summary>Opens a zlib stream of known sizes. Its header, both sizes and its checksum are verified when it is read to the end.</summary>
    internal static Stream OpenZlib(PackageArchiveIndex archive, long offset, long packed, long size, CancellationToken token) {
        if (packed <= ZlibOverhead) throw archive.Corrupt(offset, "a complete zlib stream");
        var header = new byte[2];
        archive.Position = offset;
        archive.Fill(header, header.Length, token);
        if ((header[0] & 15) != 8 || header[0] >> 4 > 7 || (header[0] << 8 | header[1]) % 31 != 0 || (header[1] & 32) != 0)
            throw archive.Corrupt(offset, "a zlib header");
        var trailer = new byte[4];
        archive.Position = offset + packed - trailer.Length;
        archive.Fill(trailer, trailer.Length, token);
        uint expected = (uint)(trailer[0] << 24 | trailer[1] << 16 | trailer[2] << 8 | trailer[3]);
        return new ZlibStream(OfficeDeflateStreamValidator.OpenInflateStream(archive.OpenWindow(offset + header.Length, packed - ZlibOverhead, token), size, token),
            expected, () => archive.Corrupt(offset + packed - trailer.Length, "the Adler-32 checksum of the zlib data"));
    }

    private static bool StartsWithXz(Stream window) {
        var magic = new byte[XzMagic.Length];
        int read = 0, count;
        while (read < magic.Length && (count = window.Read(magic, read, magic.Length - read)) > 0) read += count;
        window.Position = 0;
        return read == magic.Length && magic.AsSpan().SequenceEqual(XzMagic);
    }

    private static void CheckStoredBytes(PackageArchiveIndex archive, XarData data, CancellationToken token) {
        using IncrementalHash? hash = data.Archived!.Start();
        if (hash == null) return;
        using Stream window = archive.OpenWindow(data.Offset, data.PackedSize, token);
        var buffer = new byte[81920];
        int read;
        while ((read = window.Read(buffer, 0, buffer.Length)) > 0) hash.AppendData(buffer, 0, read);
        if (!data.Archived.Matches(hash)) throw data.Archived.Mismatch("The stored data of a XAR member");
    }

    private static void Pump(Stream source, Stream destination, CancellationToken token) {
        var buffer = new byte[81920];
        int read;
        while ((read = source.Read(buffer, 0, buffer.Length)) > 0) {
            token.ThrowIfCancellationRequested();
            destination.Write(buffer, 0, read);
        }
    }

    private static OfficeInvalidFileException WrongLength(XarData data) =>
        ArchiveCorruption.Create(XarArchiveDirectory.FormatName, data.Offset, "data of the declared sizes");

    private abstract class ForwardStream : Stream {
        public override bool CanSeek => false;
        public override long Length => throw new NotSupportedException();
        public override long Position { get => throw new NotSupportedException(); set => throw new NotSupportedException(); }
        public override void Flush() { }
        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
        public override void SetLength(long value) => throw new NotSupportedException();
    }

    private sealed class ZlibStream(Stream inflater, uint expected, Func<Exception> mismatch) : ForwardStream {
        private uint _adler = OfficeAdler32.Begin();

        public override bool CanRead => true;
        public override bool CanWrite => false;
        public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();

        public override int Read(byte[] buffer, int offset, int count) {
            if (count == 0) return 0;
            int read = inflater.Read(buffer, offset, count);
            if (read > 0) _adler = OfficeAdler32.Append(_adler, buffer, offset, read);
            else if (_adler != expected) throw mismatch();
            return read;
        }

        protected override void Dispose(bool disposing) {
            if (disposing) inflater.Dispose();
            base.Dispose(disposing);
        }
    }

    private sealed class Output : ForwardStream {
        private readonly Stream _destination;
        private readonly XarData _data;
        private readonly List<(PackageHash Expected, IncrementalHash Running)> _hashes = new();
        private long _written;

        internal Output(Stream destination, XarData data, bool stored) {
            _destination = destination; _data = data;
            Add(data.Extracted);
            // Both checksums cover the same bytes of an unencoded member, and usually are the same.
            if (stored && data.Archived is { } archived && !archived.IsSameAs(data.Extracted)) Add(archived);
        }

        private void Add(PackageHash? hash) {
            if (hash?.Start() is { } running) _hashes.Add((hash, running));
        }

        public override bool CanRead => false;
        public override bool CanWrite => true;
        public override int Read(byte[] buffer, int offset, int count) => throw new NotSupportedException();

        public override void Write(byte[] buffer, int offset, int count) {
            if (count > _data.Size - _written) throw WrongLength(_data);
            foreach (var (_, running) in _hashes) running.AppendData(buffer, offset, count);
            _destination.Write(buffer, offset, count);
            _written += count;
        }

        internal void Complete() {
            if (_written != _data.Size) throw WrongLength(_data);
            foreach (var (expected, running) in _hashes)
                if (!expected.Matches(running)) throw expected.Mismatch("The content of a XAR member");
        }

        protected override void Dispose(bool disposing) {
            if (disposing) foreach (var (_, running) in _hashes) running.Dispose();
            base.Dispose(disposing);
        }
    }
}
