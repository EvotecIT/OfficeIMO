using OfficeIMO.Archives.Rar5;
using OfficeIMO.Archives.SevenZip;

namespace OfficeIMO.Archives;

/// <summary>Identifies the container of an ordered volume set from its leading bytes. Byte-split sets can have first
/// volumes shorter than a signature, so the leading bytes are read across volumes in order.</summary>
internal static class ArchiveVolumes {
    private const int SignatureLength = 8;

    internal static ArchiveFormatKind Detect(IReadOnlyList<string> volumePaths, CancellationToken token) {
        var header = new byte[SignatureLength];
        int length = 0;
        foreach (string path in volumePaths) {
            ArgumentException.ThrowIfNullOrWhiteSpace(path);
            using (var source = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read))
                length += Fill(source, header, length, token);
            if (length == header.Length) break;
        }
        return Classify(header, length);
    }

    /// <summary>Reads seekable volumes from their beginning and restores their positions. Nonseekable volumes that are
    /// read are replaced in the returned list by wrappers that return the peeked bytes first.</summary>
    internal static ArchiveFormatKind Detect(ref IReadOnlyList<Stream> volumes, CancellationToken token) {
        var header = new byte[SignatureLength];
        int length = 0;
        Stream[]? replaced = null;
        for (int index = 0; index < volumes.Count && length < header.Length; index++) {
            Stream volume = volumes[index];
            if (volume == null || !volume.CanRead) throw new ArgumentException("Every volume must be readable.", nameof(volumes));
            if (volume.CanSeek) {
                long position = volume.Position;
                try {
                    volume.Position = 0;
                    length += Fill(volume, header, length, token);
                } finally { volume.Position = position; }
                continue;
            }
            int start = length;
            length += Fill(volume, header, length, token);
            var peeked = new byte[length - start];
            Buffer.BlockCopy(header, start, peeked, 0, peeked.Length);
            replaced ??= volumes.ToArray();
            replaced[index] = new PrefixedReadStream(peeked, peeked.Length, volume);
        }
        if (replaced != null) volumes = replaced;
        return Classify(header, length);
    }

    private static int Fill(Stream source, byte[] buffer, int offset, CancellationToken token) {
        int length = offset;
        while (length < buffer.Length) {
            token.ThrowIfCancellationRequested();
            int read = source.Read(buffer, length, buffer.Length - length);
            if (read == 0) break;
            length += read;
        }
        return length - offset;
    }

    private static ArchiveFormatKind Classify(byte[] bytes, int length) {
        if (SevenZipArchive.HasSignature(bytes, length)) return ArchiveFormatKind.SevenZip;
        if (Rar5Signature.IsRar5(bytes, length)) return ArchiveFormatKind.Rar5;
        if (Rar5Signature.IsRar4(bytes, length)) return ArchiveFormatKind.RarLegacy;
        if (length >= 4 && bytes[0] == 'M' && bytes[1] == 'S' && bytes[2] == 'C' && bytes[3] == 'F') return ArchiveFormatKind.Cab;
        // A local file header, the split-archive marker or the single-segment "PK00" marker.
        if (length >= 4 && bytes[0] == 'P' && bytes[1] == 'K'
            && (bytes[2] == 3 && bytes[3] == 4 || bytes[2] == 7 && bytes[3] == 8 || bytes[2] == '0' && bytes[3] == '0'))
            return ArchiveFormatKind.Zip;
        throw new NotSupportedException("The first volume is not a ZIP, 7z, CAB, legacy RAR or RAR5 volume.");
    }

    /// <summary>Returns peeked bytes before the rest of a nonseekable stream. The inner stream is left open.</summary>
    private sealed class PrefixedReadStream : Stream {
        private readonly byte[] _prefix;
        private readonly int _prefixLength;
        private readonly Stream _inner;
        private int _offset;
        internal PrefixedReadStream(byte[] prefix, int prefixLength, Stream inner) {
            _prefix = prefix; _prefixLength = prefixLength; _inner = inner;
        }
        public override bool CanRead => true;
        public override bool CanSeek => false;
        public override bool CanWrite => false;
        public override long Length => throw new NotSupportedException();
        public override long Position { get => throw new NotSupportedException(); set => throw new NotSupportedException(); }
        public override int Read(byte[] buffer, int offset, int count) {
            if (_offset < _prefixLength) {
                int copied = Math.Min(count, _prefixLength - _offset);
                Buffer.BlockCopy(_prefix, _offset, buffer, offset, copied);
                _offset += copied;
                return copied;
            }
            return _inner.Read(buffer, offset, count);
        }
        public override void Flush() { }
        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
        public override void SetLength(long value) => throw new NotSupportedException();
        public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();
    }
}
