using System.Security.Cryptography;
using OfficeIMO.Archives.Compression;

namespace OfficeIMO.Archives.LinuxPackages;

/// <summary>Decompresses the parts of an RPM or Debian package into private staging.</summary>
internal static class LinuxPackagePayload {
    /// <summary>The most a payload can decode to: the expanded-size limit plus the same per-entry header allowance as TAR.</summary>
    internal static long Maximum(ArchiveLimits limits) {
        long allowance = 8192L * limits.Entries + 1024L * 1024;
        return limits.Expanded > long.MaxValue - allowance ? long.MaxValue : limits.Expanded + allowance;
    }

    /// <summary>Decodes a complete part. The caller owns the returned stream. Returns whether the codec's own checksum
    /// covered the content.</summary>
    internal static bool Decode(StreamCodec codec, Stream source, ArchiveSpillStream destination, long maximum, string limitName,
        ArchiveLimits limits, ArchiveBlockBudget budget, IReadOnlyList<IncrementalHash> hashes, CancellationToken token) {
        source.Position = 0;
        using var sink = new Sink(destination, maximum, limitName, hashes);
        bool checksummed = false;
        if (codec == StreamCodec.LzmaAlone) {
            LzmaMemberDecoder.DecodeAlone(source, sink, limits, budget, token, Maximum(limits));
        } else if (codec == StreamCodec.None) {
            budget.Charge(source.Length, source.Length);
            var buffer = new byte[81920];
            int read;
            while ((read = source.Read(buffer, 0, buffer.Length)) > 0) {
                token.ThrowIfCancellationRequested();
                sink.Write(buffer, 0, read);
            }
        } else {
            // The sink holds the part to its own limit; the decoder's limit only names the general one.
            checksummed = StreamCodecs.Decompress(codec, source, sink, Maximum(limits), limits, budget, token).Checksummed;
        }
        token.ThrowIfCancellationRequested();
        destination.Position = 0;
        return checksummed;
    }

    internal static ArchiveCompression Compression(StreamCodec codec) => codec switch {
        StreamCodec.GZip => ArchiveCompression.GZip,
        StreamCodec.BZip2 => ArchiveCompression.BZip2,
        StreamCodec.Xz => ArchiveCompression.Xz,
        StreamCodec.LzmaAlone => ArchiveCompression.Lzma,
        StreamCodec.Zstandard => ArchiveCompression.Zstandard,
        StreamCodec.Lz4 => ArchiveCompression.Lz4,
        StreamCodec.Lzip => ArchiveCompression.Lzip,
        StreamCodec.UnixCompress => ArchiveCompression.UnixCompress,
        _ => ArchiveCompression.Stored
    };

    internal sealed class Sink(Stream destination, long maximum, string limitName, IReadOnlyList<IncrementalHash> hashes) : Stream {
        private long _written;

        public override void Write(byte[] buffer, int offset, int count) {
            if (count > maximum - _written) throw ArchiveLimits.Exceeded(limitName, maximum);
            foreach (IncrementalHash hash in hashes) hash.AppendData(buffer, offset, count);
            destination.Write(buffer, offset, count);
            _written += count;
        }

        public override bool CanRead => false;
        public override bool CanSeek => false;
        public override bool CanWrite => true;
        public override long Length => _written;
        public override long Position { get => _written; set => throw new NotSupportedException(); }
        public override void Flush() { }
        public override int Read(byte[] buffer, int offset, int count) => throw new NotSupportedException();
        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
        public override void SetLength(long value) => throw new NotSupportedException();
    }
}
