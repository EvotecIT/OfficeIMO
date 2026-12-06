namespace OfficeIMO.Archives.Rar5;

internal sealed partial class Rar5Archive {
    private static long PackedChecksumWork(Member member) {
        long work = 0;
        // The last part's integrity is over the unpacked member and is already included in decode work.
        for (int index = 0; index < member.Parts.Count - 1; index++) {
            Part part = member.Parts[index];
            if (part.Integrity.Crc.HasValue) work = checked(work + part.Length);
            if (part.Integrity.Hash != null) work = checked(work + part.Length);
        }
        return work;
    }

    /// <summary>Feeds one decoder with the packed ranges in order, hashing intermediate parts as their bytes are read.</summary>
    private sealed class PackedMemberReader {
        private readonly Member _member;
        private readonly CancellationToken _token;
        private int _index = -1;
        private Part _part;
        private long _remaining;
        private PayloadVerification? _checksum;

        internal PackedMemberReader(Member member, CancellationToken token) {
            _member = member;
            _token = token;
        }

        internal int Read(byte[] buffer, int count) => Read(buffer, 0, count);

        internal int Read(byte[] buffer, int offset, int count) {
            if (_remaining == 0) {
                if (_index == _member.Parts.Count - 1) return 0;
                _part = _member.Parts[++_index];
                _remaining = _part.Length;
                _part.Source.Position = _part.Offset;
                _checksum = _index < _member.Parts.Count - 1 && _part.Integrity.IsVerifiable
                    ? new PayloadVerification(_part.Integrity) : null;
            }

            int read = _part.Source.Read(buffer, offset, (int)Math.Min(count, _remaining));
            _token.ThrowIfCancellationRequested();
            if (read == 0) throw Location(_part.Volume, _part.Offset, "The RAR5 packed data is truncated.");
            _remaining -= read;
            _checksum?.Append(buffer, offset, read);
            if (_remaining == 0 && _checksum != null) {
                try {
                    _checksum.Check(_member.Path, _part.Offset, _token);
                } catch (Exception error) when (error is InvalidDataException or ArchiveCorruptionException) {
                    throw Location(_part.Volume, _part.Offset, "The packed RAR5 split part failed verification. " + error.Message, error);
                }
            }
            return read;
        }
    }
}
