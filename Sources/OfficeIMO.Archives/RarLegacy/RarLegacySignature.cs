using OfficeIMO.Archives.Rar5;
using OfficeIMO.Drawing;

namespace OfficeIMO.Archives.RarLegacy;

/// <summary>Finds the legacy RAR marker behind the executable module of a self-extracting archive.</summary>
internal static class RarLegacySignature {
    private const int MaximumPrefixBytes = 1024 * 1024;
    private const int MarkerBytes = 7;
    private const int MainBytes = 14;
    private const int CandidateBytes = MarkerBytes + MainBytes;

    /// <summary>Looks for a marker followed by a main header with a valid checksum, past any that has none. A valid RAR5
    /// archive before it wins, because it can hold a legacy archive as a stored member. Restores the position.</summary>
    internal static bool TryFind(Stream source, CancellationToken token, out long offset, out bool isVolume) {
        long original = source.Position;
        offset = 0;
        isVolume = false;
        if (source.Length < CandidateBytes - 1) return false;
        try {
            var buffer = new byte[65536 + CandidateBytes];
            long start = 0, firstRar5 = -1;
            int carried = 0;
            source.Position = 0;
            while (start <= MaximumPrefixBytes) {
                int count = carried;
                while (count < buffer.Length) {
                    token.ThrowIfCancellationRequested();
                    int read = source.Read(buffer, count, buffer.Length - count);
                    if (read == 0) break;
                    count += read;
                }
                bool last = count < buffer.Length;
                int end = last ? count : count - CandidateBytes;
                for (int i = 0; i < end && start + i <= MaximumPrefixBytes; i++) {
                    if (buffer[i] != (byte)'R') continue;
                    if (firstRar5 < 0 && Rar5Signature.IsRar5(buffer, count, i)) firstRar5 = start + i;
                    if (!Rar5Signature.IsRar4(buffer, count, i) || !HasMainHeader(buffer, i + MarkerBytes, count, source.Length - start)) continue;
                    if (firstRar5 >= 0 && HasRar5Header(source, firstRar5 + 8, token)) return false;
                    offset = start + i;
                    isVolume = (buffer[i + MarkerBytes + 3] & 1) != 0;
                    return true;
                }
                if (last) break;
                start += end;
                carried = CandidateBytes;
                Buffer.BlockCopy(buffer, end, buffer, 0, carried);
            }
            return false;
        } finally {
            source.Position = original;
        }
    }

    private static bool HasMainHeader(byte[] buffer, int at, int count, long available) {
        if (count - at < 13 || buffer[at + 2] != 0x73) return false;
        int size = buffer[at + 5] | buffer[at + 6] << 8;
        if (size < 13 || size > available - at) return false;
        int stored = buffer[at] | buffer[at + 1] << 8;
        // The checksum leaves out an embedded comment, and may leave out a trailing encryption-version byte.
        return Matches(11) || size == MainBytes && count - at >= MainBytes && Matches(12);

        bool Matches(int length) => stored ==
            (OfficeCrc32.Complete(OfficeCrc32.Append(OfficeCrc32.Begin(), buffer, at + 2, length)) & 0xffff);
    }

    /// <summary>Checks the first RAR5 block: a CRC-32 over its variable-length size and header.</summary>
    private static bool HasRar5Header(Stream source, long offset, CancellationToken token) {
        source.Position = offset;
        var prefix = new byte[7];
        if (!Read(prefix, 0, prefix.Length)) return false;
        int size = 0, sizeBytes = 0;
        do {
            if (sizeBytes == 3) return false;
            size |= (prefix[4 + sizeBytes] & 0x7f) << (7 * sizeBytes);
        } while ((prefix[4 + sizeBytes++] & 0x80) != 0);
        if (size < 2 || size > source.Length - offset - 4 - sizeBytes) return false;
        var header = new byte[sizeBytes + size];
        source.Position = offset + 4;
        if (!Read(header, 0, header.Length)) return false;
        uint expected = (uint)(prefix[0] | prefix[1] << 8 | prefix[2] << 16) | (uint)prefix[3] << 24;
        return OfficeCrc32.Complete(OfficeCrc32.Append(OfficeCrc32.Begin(), header, 0, header.Length)) == expected;

        bool Read(byte[] buffer, int at, int length) {
            while (length > 0) {
                token.ThrowIfCancellationRequested();
                int read = source.Read(buffer, at, length);
                if (read == 0) return false;
                at += read;
                length -= read;
            }
            return true;
        }
    }
}
