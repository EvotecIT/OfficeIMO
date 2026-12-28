using OfficeIMO.Archives.Compression;

namespace OfficeIMO.Archives;

/// <summary>A single-stream compression wrapper for a file or TAR archive.</summary>
internal enum StreamCodec {
    None,
    GZip,
    Zstandard,
    Xz,
    Lzip,
    Lz4,
    BZip2,
    LzmaAlone,
    UnixCompress,
    Brotli
}

/// <summary>Detects and decompresses the single-stream codecs that wrap TAR archives and single files.</summary>
internal static class StreamCodecs {
    internal static ArchiveFormatKind? FormatFromSourceName(string? sourceName) {
        if (sourceName == null) return null;
        if (sourceName.EndsWith(".tar.br", StringComparison.OrdinalIgnoreCase)) return ArchiveFormatKind.TarBrotli;
        if (sourceName.EndsWith(Suffix(StreamCodec.Brotli), StringComparison.OrdinalIgnoreCase)) return ArchiveFormatKind.Brotli;
        if (sourceName.EndsWith(Suffix(StreamCodec.LzmaAlone), StringComparison.OrdinalIgnoreCase)) return ArchiveFormatKind.LzmaAlone;
        return null;
    }

    /// <summary>Identifies wrappers with magic signatures using up to eight bytes.</summary>
    internal static StreamCodec Detect(byte[] bytes, int length) {
        if (GZipContent.HasSignature(bytes, length)) return StreamCodec.GZip;
        if (length >= 2 && bytes[0] == 0x1f && bytes[1] == 0x9d) return StreamCodec.UnixCompress;
        if (length >= 4 && bytes[0] == (byte)'B' && bytes[1] == (byte)'Z' && bytes[2] == (byte)'h'
            && bytes[3] >= (byte)'1' && bytes[3] <= (byte)'9') return StreamCodec.BZip2;
        if (length >= 4 && bytes[1] == 0xB5 && bytes[2] == 0x2F && bytes[3] == 0xFD && bytes[0] == 0x28) return StreamCodec.Zstandard;
        if (length >= 4) {
            uint magic = ArchiveLittleEndian.Read32(bytes, 0);
            if (magic is Lz4FrameDecoder.Magic or Lz4FrameDecoder.LegacyMagic) return StreamCodec.Lz4;
            // This prefix is shared with LZ4. A seekable caller resolves it after checking for a plain TAR.
            if (Lz4FrameDecoder.IsSkippable(magic)) return StreamCodec.Zstandard;
        }
        if (length >= 6 && bytes[0] == 0xFD && bytes[1] == (byte)'7' && bytes[2] == (byte)'z' && bytes[3] == (byte)'X'
            && bytes[4] == (byte)'Z' && bytes[5] == 0) return StreamCodec.Xz;
        if (length >= 4 && bytes[0] == (byte)'L' && bytes[1] == (byte)'Z' && bytes[2] == (byte)'I' && bytes[3] == (byte)'P') return StreamCodec.Lzip;
        return StreamCodec.None;
    }

    /// <summary>Distinguishes wrappers after a leading skippable frame shared by LZ4 and Zstandard.
    /// Preserves the source position and leaves invalid or skippable-only streams to the Zstandard decoder.</summary>
    internal static StreamCodec ResolveSkippable(StreamCodec detected, byte[] prefix, int length, Stream source,
        ArchiveBlockBudget budget, CancellationToken token) {
        if (detected != StreamCodec.Zstandard || length < 4
            || !Lz4FrameDecoder.IsSkippable(ArchiveLittleEndian.Read32(prefix, 0))) return detected;
        long position = source.Position;
        var header = new byte[8];
        try {
            source.Position = 0;
            long end = source.Length;
            while (end - source.Position >= 4) {
                token.ThrowIfCancellationRequested();
                budget.Charge(0, 8); // One magic and optional length field. Skipped bytes are not read by detection.
                if (!Read(4)) return detected;
                uint magic = ArchiveLittleEndian.Read32(header, 0);
                if (magic is Lz4FrameDecoder.Magic or Lz4FrameDecoder.LegacyMagic) return StreamCodec.Lz4;
                if (!Lz4FrameDecoder.IsSkippable(magic) || !Read(4)) return detected;
                uint skip = ArchiveLittleEndian.Read32(header, 0);
                if (skip > end - source.Position) return detected;
                source.Position += skip;
            }
            return detected;
        } finally {
            source.Position = position;
        }

        bool Read(int count) {
            for (int offset = 0; offset < count;) {
                token.ThrowIfCancellationRequested();
                int read = source.Read(header, offset, count - offset);
                if (read <= 0) return false;
                offset += read;
            }
            return true;
        }
    }

    /// <summary>The TAR-wrapped format for <paramref name="codec"/>.</summary>
    internal static ArchiveFormatKind TarFormat(StreamCodec codec) => codec switch {
        StreamCodec.GZip => ArchiveFormatKind.TarGZip,
        StreamCodec.Zstandard => ArchiveFormatKind.TarZstandard,
        StreamCodec.Xz => ArchiveFormatKind.TarXz,
        StreamCodec.Lzip => ArchiveFormatKind.TarLzip,
        StreamCodec.Lz4 => ArchiveFormatKind.TarLz4,
        StreamCodec.BZip2 => ArchiveFormatKind.TarBZip2,
        StreamCodec.UnixCompress => ArchiveFormatKind.TarUnixCompress,
        StreamCodec.Brotli => ArchiveFormatKind.TarBrotli,
        _ => ArchiveFormatKind.Tar
    };

    /// <summary>The single-file format for <paramref name="codec"/>.</summary>
    internal static ArchiveFormatKind FileFormat(StreamCodec codec) => codec switch {
        StreamCodec.GZip => ArchiveFormatKind.GZip,
        StreamCodec.Zstandard => ArchiveFormatKind.Zstandard,
        StreamCodec.Xz => ArchiveFormatKind.Xz,
        StreamCodec.Lzip => ArchiveFormatKind.Lzip,
        StreamCodec.Lz4 => ArchiveFormatKind.Lz4,
        StreamCodec.BZip2 => ArchiveFormatKind.BZip2,
        StreamCodec.LzmaAlone => ArchiveFormatKind.LzmaAlone,
        StreamCodec.UnixCompress => ArchiveFormatKind.UnixCompress,
        StreamCodec.Brotli => ArchiveFormatKind.Brotli,
        _ => throw new ArgumentOutOfRangeException(nameof(codec))
    };

    /// <summary>The codec behind a TAR-wrapped or single-file format, or None.</summary>
    internal static StreamCodec Of(ArchiveFormatKind format) => format switch {
        ArchiveFormatKind.TarGZip or ArchiveFormatKind.GZip => StreamCodec.GZip,
        ArchiveFormatKind.TarZstandard or ArchiveFormatKind.Zstandard => StreamCodec.Zstandard,
        ArchiveFormatKind.TarXz or ArchiveFormatKind.Xz => StreamCodec.Xz,
        ArchiveFormatKind.TarLzip or ArchiveFormatKind.Lzip => StreamCodec.Lzip,
        ArchiveFormatKind.TarLz4 or ArchiveFormatKind.Lz4 => StreamCodec.Lz4,
        ArchiveFormatKind.TarBZip2 or ArchiveFormatKind.BZip2 => StreamCodec.BZip2,
        ArchiveFormatKind.LzmaAlone => StreamCodec.LzmaAlone,
        ArchiveFormatKind.TarUnixCompress or ArchiveFormatKind.UnixCompress => StreamCodec.UnixCompress,
        ArchiveFormatKind.TarBrotli or ArchiveFormatKind.Brotli => StreamCodec.Brotli,
        _ => StreamCodec.None
    };

    /// <summary>File-name suffixes that a single compressed file conventionally carries.</summary>
    internal static string Suffix(StreamCodec codec) => codec switch {
        StreamCodec.GZip => ".gz",
        StreamCodec.Zstandard => ".zst",
        StreamCodec.Xz => ".xz",
        StreamCodec.Lzip => ".lz",
        StreamCodec.Lz4 => ".lz4",
        StreamCodec.BZip2 => ".bz2",
        StreamCodec.LzmaAlone => ".lzma",
        StreamCodec.UnixCompress => ".Z",
        StreamCodec.Brotli => ".br",
        _ => string.Empty
    };

    internal static string FileName(StreamCodec codec, string? storedName, string? sourceName) {
        // The gzip specification leaves out directories, but some programs store them.
        string stored = storedName == null ? string.Empty : storedName.Substring(storedName.LastIndexOfAny(new[] { '/', '\\' }) + 1);
        if (stored.Length != 0) return stored;
        string suffix = Suffix(codec);
        return sourceName != null && sourceName.EndsWith(suffix, StringComparison.OrdinalIgnoreCase) && sourceName.Length > suffix.Length
            ? sourceName.Substring(0, sourceName.Length - suffix.Length) : "content";
    }

    /// <summary>Decodes a Zstandard stream like <see cref="Decompress"/>, but returns TAR content that fits in memory in
    /// <paramref name="kept"/> instead of writing it.</summary>
    /// <returns>Whether every frame carried a checksum.</returns>
    internal static bool DecompressZstandardTar(Stream source, Stream destination, long maximumOutput, int memoryLimit, ArchiveLimits limits,
        ArchiveBlockBudget budget, CancellationToken token, out ArraySegment<byte> kept) =>
        ZstandardDecoder.DecodeTar(source, destination, ZstandardSettings(maximumOutput, limits, budget, token),
            memoryLimit, out kept).Checksummed;

    private static ZstandardDecoderSettings ZstandardSettings(long maximumOutput, ArchiveLimits limits, ArchiveBlockBudget budget,
        CancellationToken token) => new(maximumOutput, nameof(ArchiveExtractionOptions.MaxExpandedBytes), limits.Window, budget, null, null, token);

    /// <summary>Decodes a wrapper once into bounded staging and returns its charged work and optional gzip header.</summary>
    /// <remarks>The other codecs write each block as it decodes; <paramref name="keepDamagedPrefix"/> makes gzip do the
    /// same for a damaged member, for recovery.</remarks>
    internal static (GZipReadResult? GZip, long Work, bool Checksummed) Decompress(StreamCodec codec, Stream source, Stream destination,
        long maximumOutput, ArchiveLimits limits, ArchiveBlockBudget budget, CancellationToken token, bool keepDamagedPrefix = false) {
        const string limitName = nameof(ArchiveExtractionOptions.MaxExpandedBytes);
        GZipReadResult? gzip = null;
        bool checksummed = true;
        switch (codec) {
            case StreamCodec.GZip:
                gzip = GZipContent.Decompress(source, destination, maximumOutput, limits, limitName, token, budget: budget,
                    keepDamagedPrefix: keepDamagedPrefix);
                break;
            case StreamCodec.Zstandard:
                checksummed = ZstandardDecoder.Decode(source, destination, ZstandardSettings(maximumOutput, limits, budget, token)).Checksummed;
                break;
            case StreamCodec.Xz:
                checksummed = XzDecoder.Decode(source, destination,
                    new CompressedStreamSettings(maximumOutput, limitName, limits.Window, budget, null, token)).Checksummed;
                break;
            case StreamCodec.Lzip:
                LzipDecoder.Decode(source, destination, new CompressedStreamSettings(maximumOutput, limitName, limits.Window, budget, null, token));
                break;
            case StreamCodec.Lz4:
                checksummed = Lz4FrameDecoder.Decode(source, destination,
                    new CompressedStreamSettings(maximumOutput, limitName, limits.Window, budget, null, token)).Checksummed;
                break;
            case StreamCodec.BZip2:
                BZip2Decoder.Decode(source, destination.Write, maximumOutput, limitName, budget, token, allowConcatenated: true);
                break;
            case StreamCodec.UnixCompress:
                UnixCompressDecoder.Decode(source, destination,
                    new CompressedStreamSettings(maximumOutput, limitName, limits.Window, budget, null, token));
                checksummed = false;
                break;
            default:
                throw new ArgumentOutOfRangeException(nameof(codec));
        }
        return (gzip, budget.Work, checksummed);
    }
}
