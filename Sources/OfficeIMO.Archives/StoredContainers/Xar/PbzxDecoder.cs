using OfficeIMO.Archives.Compression;

namespace OfficeIMO.Archives.Xar;

/// <summary>Reads the pbzx container of installer payloads: chunks that are xz streams, or stored when they would not shrink.</summary>
internal static class PbzxDecoder {
    private const string FormatName = "pbzx";
    private const string ChunkLength = "PbzxChunkLength";
    private const int HeaderLength = 12;

    internal static bool HasSignature(byte[] data) => data[0] == 'p' && data[1] == 'b' && data[2] == 'z' && data[3] == 'x';

    internal static void Decode(Stream source, Stream destination, ArchiveLimits limits, ArchiveBlockBudget budget, CancellationToken token) {
        var header = new byte[16];
        source.Position = 0;
        Fill(source, header, HeaderLength);
        ulong largest = Read64(header, 4);
        var buffer = new byte[81920];
        while (source.Position < source.Length) {
            token.ThrowIfCancellationRequested();
            long start = source.Position;
            budget.Charge(0, header.Length);
            Fill(source, header, header.Length);
            ulong size = Read64(header, 0), packed = Read64(header, 8);
            if (size == 0 || size > largest || packed == 0 || packed > size || packed > (ulong)(source.Length - source.Position))
                throw ArchiveCorruption.Create(FormatName, start, "a chunk no larger than its content and inside the payload");
            if (packed == size) {
                budget.Charge((long)size, (long)size);
                for (long remaining = (long)size; remaining > 0;) {
                    token.ThrowIfCancellationRequested();
                    int count = (int)Math.Min(buffer.Length, remaining);
                    Fill(source, buffer, count);
                    destination.Write(buffer, 0, count);
                    remaining -= count;
                }
                continue;
            }
            long data = source.Position;
            using var window = new Core.Internal.SeekableReadWindowStream(source, data, (long)packed, cancellationToken: token);
            long decoded;
            try {
                decoded = XzDecoder.Decode(window, destination,
                    new CompressedStreamSettings((long)size, ChunkLength, limits.Window, budget, null, token)).Length;
            } catch (OfficeLimitExceededException error) when (error.LimitName == ChunkLength) {
                throw ArchiveCorruption.Create(FormatName, start, "a chunk of its declared size");
            } catch (OfficeInvalidFileException error) {
                throw ArchiveCorruption.Rebase(error, data);
            }
            if (decoded != (long)size) throw ArchiveCorruption.Create(FormatName, start, "a chunk of its declared size");
            source.Position = data + (long)packed;
        }
    }

    private static void Fill(Stream source, byte[] buffer, int count) {
        for (int read = 0; read < count;) {
            int next = source.Read(buffer, read, count - read);
            if (next == 0) throw ArchiveCorruption.Create(FormatName, source.Position, "a complete chunk");
            read += next;
        }
    }

    private static ulong Read64(byte[] data, int offset) {
        ulong value = 0;
        for (int i = 0; i < 8; i++) value = value << 8 | data[offset + i];
        return value;
    }
}
