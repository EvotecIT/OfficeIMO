using OfficeIMO.Drawing;

namespace OfficeIMO.Archives.SevenZip;

/// <summary>Locates a CRC-valid start header within an explicitly bounded prefix.</summary>
internal static class SevenZipEnvelope {
    // Every byte of the prefix is compared, so the search stays bounded even when the caller allows more for ZIP.
    internal const int MaximumPrefix = 8 * 1024 * 1024;
    internal const int HeaderSize = 32;
    private const int ReadSize = 65536;

    internal static bool TryFind(Stream source, int maximumPrefix, CancellationToken token, out long start) {
        start = 0;
        long lastCandidate = Math.Min(source.Length - HeaderSize, Math.Min(maximumPrefix, MaximumPrefix));
        if (lastCandidate < 0) return false;
        long restore = source.Position;
        try {
            source.Position = 0;
            var bytes = new byte[(int)Math.Min(lastCandidate + HeaderSize, ReadSize + HeaderSize - 1)];
            int retained = 0;
            for (long origin = 0; origin <= lastCandidate;) {
                token.ThrowIfCancellationRequested();
                int extent = (int)Math.Min(bytes.Length, lastCandidate + HeaderSize - origin);
                SevenZipInput.Fill(source, bytes, retained, extent - retained, token);
                int available = extent - HeaderSize + 1;
                for (int i = 0; i < available; i++) {
                    if (bytes[i] != '7' || !SevenZipArchive.HasSignature(bytes, i, HeaderSize) || bytes[i + 6] != 0) continue;
                    if (ArchiveLittleEndian.Read32(bytes, i + 8) == OfficeCrc32.Compute(bytes, i + 12, 20)) {
                        start = origin + i;
                        return true;
                    }
                }
                origin += available;
                retained = extent - available;
                Buffer.BlockCopy(bytes, available, bytes, 0, retained);
            }
            return false;
        } finally {
            source.Position = restore;
        }
    }
}
