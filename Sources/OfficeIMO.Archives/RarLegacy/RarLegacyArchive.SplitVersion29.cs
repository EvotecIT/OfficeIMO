using OfficeIMO.Drawing;

namespace OfficeIMO.Archives.RarLegacy;

internal sealed partial class RarLegacyArchive {
    private bool HasVersion29SplitEnvelope(int mainFlags, CancellationToken token) {
        const int first = FirstVolume | VolumeFlag;
        int volumeFlags = mainFlags & ~SolidArchive;
        if (volumeFlags != first && volumeFlags != (first | NewNaming)) return false;
        int allowedDependencies = SplitBefore | SplitAfter | DirectoryDictionary;
        if ((mainFlags & SolidArchive) != 0) allowedDependencies |= SolidFile;
        for (int i = 0; i < _volumes.Length; i++) {
            token.ThrowIfCancellationRequested();
            bool nonfinal = i < _volumes.Length - 1;
            Volume volume = _volumes[i];
            // The seven reserved zero bytes are optional. IndexVolume has already checked
            // continuation flags, volume order and the full footer, including its padding.
            if (volume.Trailer is not Footer footer || (footer.Flags & ~4) != (nonfinal ? 0x400b : 0x400a)) return false;
        }

        foreach (Member member in _members) {
            token.ThrowIfCancellationRequested();
            FileRecord file = member.Identity;
            if (file is not { Host: 3, Version: 29, Method: >= 0x31 and <= 0x35, IsDirectory: false, Unpacked: > 0 } ||
                (file.Attributes & 0xf000) != 0x8000 || (file.Flags & ~(allowedDependencies | NeutralFileFlags)) != LongBlock) return false;
            foreach (Part part in member.Parts) {
                token.ThrowIfCancellationRequested();
                if (part.Length == 0) return false;
            }
        }
        return true;
    }

    /// <summary>Checks every part but the last against its own checksum over the packed bytes, encrypted or not.</summary>
    private void VerifyIntermediateParts(Member member, CancellationToken token) {
        if (member.Parts.Count < 2) return;
        // Counted separately from both footer work and the decoder reads. Include bytes bypassed by its cached prefix.
        var buffer = new byte[65536];
        for (int i = 0; i < member.Parts.Count - 1; i++) {
            Part part = member.Parts[i];
            uint crc = OfficeCrc32.Begin();
            ReadPart(_volumes[part.Volume].Source, part.Offset, part.Length, buffer, ref crc, token);
            if (OfficeCrc32.Complete(crc) != part.Crc)
                throw Invalid("The legacy RAR split compressed part checksum does not match.");
        }
    }

    private Stream OpenVerifiedVersion29Body(Member member, int prefixBits, CancellationToken token) {
        VerifyIntermediateParts(member, token);
        int bodyByte = prefixBits / 8;
        return OpenVersion29PackedRange(member, bodyByte, member.PackedLength - bodyByte, token);
    }

    /// <summary>A bounded, forward-only view of packed data slices. Physical headers and footers never enter the codec.</summary>
    private sealed class PackedPartsStream : Stream {
        private readonly Volume[] _volumes;
        private readonly IReadOnlyList<Part> _parts;
        private readonly CancellationToken _token;
        private int _partIndex;
        private long _partOffset;
        private long _position;

        internal PackedPartsStream(Volume[] volumes, IReadOnlyList<Part> parts, long start, long length, CancellationToken token) {
            _volumes = volumes;
            _parts = parts;
            _token = token;
            _partOffset = start;
            Length = length;
            MoveToData();
        }

        public override int Read(byte[] buffer, int offset, int count) {
            ArgumentNullException.ThrowIfNull(buffer);
            if (offset < 0 || count < 0 || offset > buffer.Length - count) throw new ArgumentOutOfRangeException(nameof(offset));
            _token.ThrowIfCancellationRequested();
            if (count == 0 || _position == Length) return 0;
            MoveToData();
            if (_partIndex >= _parts.Count) throw Invalid("The legacy RAR split packed stream ends before its declared length.");
            Part part = _parts[_partIndex];
            Stream source = _volumes[part.Volume].Source;
            source.Position = part.Offset + _partOffset;
            int take = (int)Math.Min(count, Math.Min(Length - _position, part.Length - _partOffset));
            int read = source.Read(buffer, offset, take);
            if (read == 0) throw Invalid("The legacy RAR volume ended before its declared packed part boundary.");
            _partOffset += read;
            _position += read;
            return read;
        }

        private void MoveToData() {
            while (_partIndex < _parts.Count && _partOffset >= _parts[_partIndex].Length) {
                _token.ThrowIfCancellationRequested();
                _partOffset -= _parts[_partIndex].Length;
                _partIndex++;
            }
        }

        public override bool CanRead => true;
        public override bool CanSeek => false;
        public override bool CanWrite => false;
        public override long Length { get; }
        public override long Position { get => _position; set => throw new NotSupportedException(); }
        public override void Flush() { }
        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
        public override void SetLength(long value) => throw new NotSupportedException();
        public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();
    }
}
