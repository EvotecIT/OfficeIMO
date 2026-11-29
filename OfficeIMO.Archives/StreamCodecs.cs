using OfficeIMO.Archives.Compression;

namespace OfficeIMO.Archives;

/// <summary>A single-stream compression wrapper that can hold a TAR archive or one file.</summary>
internal enum StreamCodec {
    None,
    GZip,
    Zstandard,
    Xz,
    Lzip
}

/// <summary>Detects and decompresses the single-stream codecs that wrap TAR archives and single files.</summary>
internal static class StreamCodecs {
    /// <summary>Identifies a codec from its magic bytes; eight bytes are enough for every codec.</summary>
    internal static StreamCodec Detect(byte[] bytes, int length) {
        if (GZipContent.HasSignature(bytes, length)) return StreamCodec.GZip;
        if (length >= 4 && bytes[1] == 0xB5 && bytes[2] == 0x2F && bytes[3] == 0xFD && bytes[0] == 0x28) return StreamCodec.Zstandard;
        // A Zstandard skippable frame may come first: magic 0x184D2A50 to 0x184D2A5F, little-endian.
        if (length >= 4 && (bytes[0] & 0xF0) == 0x50 && bytes[1] == 0x2A && bytes[2] == 0x4D && bytes[3] == 0x18) return StreamCodec.Zstandard;
        if (length >= 6 && bytes[0] == 0xFD && bytes[1] == (byte)'7' && bytes[2] == (byte)'z' && bytes[3] == (byte)'X'
            && bytes[4] == (byte)'Z' && bytes[5] == 0) return StreamCodec.Xz;
        if (length >= 4 && bytes[0] == (byte)'L' && bytes[1] == (byte)'Z' && bytes[2] == (byte)'I' && bytes[3] == (byte)'P') return StreamCodec.Lzip;
        return StreamCodec.None;
    }

    /// <summary>The TAR-wrapped format for <paramref name="codec"/>.</summary>
    internal static ArchiveFormat TarFormat(StreamCodec codec) => codec switch {
        StreamCodec.GZip => ArchiveFormat.TarGZip,
        StreamCodec.Zstandard => ArchiveFormat.TarZstandard,
        StreamCodec.Xz => ArchiveFormat.TarXz,
        StreamCodec.Lzip => ArchiveFormat.TarLzip,
        _ => ArchiveFormat.Tar
    };

    /// <summary>The single-file format for <paramref name="codec"/>.</summary>
    internal static ArchiveFormat FileFormat(StreamCodec codec) => codec switch {
        StreamCodec.GZip => ArchiveFormat.GZip,
        StreamCodec.Zstandard => ArchiveFormat.Zstandard,
        StreamCodec.Xz => ArchiveFormat.Xz,
        StreamCodec.Lzip => ArchiveFormat.Lzip,
        _ => throw new ArgumentOutOfRangeException(nameof(codec))
    };

    /// <summary>The codec behind a TAR-wrapped or single-file format, or None.</summary>
    internal static StreamCodec Of(ArchiveFormat format) => format switch {
        ArchiveFormat.TarGZip or ArchiveFormat.GZip => StreamCodec.GZip,
        ArchiveFormat.TarZstandard or ArchiveFormat.Zstandard => StreamCodec.Zstandard,
        ArchiveFormat.TarXz or ArchiveFormat.Xz => StreamCodec.Xz,
        ArchiveFormat.TarLzip or ArchiveFormat.Lzip => StreamCodec.Lzip,
        _ => StreamCodec.None
    };

    /// <summary>File-name suffixes that a single compressed file conventionally carries.</summary>
    internal static string Suffix(StreamCodec codec) => codec switch {
        StreamCodec.GZip => ".gz",
        StreamCodec.Zstandard => ".zst",
        StreamCodec.Xz => ".xz",
        StreamCodec.Lzip => ".lz",
        _ => string.Empty
    };

    internal static string FileName(StreamCodec codec, string? storedName, string? sourceName) {
        if (!string.IsNullOrEmpty(storedName)) return storedName!;
        string suffix = Suffix(codec);
        return sourceName != null && sourceName.EndsWith(suffix, StringComparison.OrdinalIgnoreCase) && sourceName.Length > suffix.Length
            ? sourceName.Substring(0, sourceName.Length - suffix.Length) : "content";
    }

    /// <summary>Decodes a wrapper once into bounded staging and returns its charged work and optional gzip header.</summary>
    internal static (GZipReadResult? GZip, long Work, bool Checksummed) Decompress(StreamCodec codec, Stream source, Stream destination,
        long maximumOutput, ArchiveLimits limits, CancellationToken token) {
        const string limitName = nameof(ArchiveExtractionOptions.MaxExpandedBytes);
        var budget = new ArchiveBlockBudget(limits);
        GZipReadResult? gzip = null;
        bool checksummed = true;
        switch (codec) {
            case StreamCodec.GZip:
                gzip = GZipContent.Decompress(source, destination, maximumOutput, limits, limitName, token, budget: budget);
                break;
            case StreamCodec.Zstandard:
                checksummed = ZstandardDecoder.Decode(source, destination, new ZstandardDecoderSettings(maximumOutput, limitName, limits.Window,
                    budget, null, null, token)).Checksummed;
                break;
            case StreamCodec.Xz:
                checksummed = XzDecoder.Decode(source, destination,
                    new CompressedStreamSettings(maximumOutput, limitName, limits.Window, budget, null, token)).Checksummed;
                break;
            case StreamCodec.Lzip:
                LzipDecoder.Decode(source, destination, new CompressedStreamSettings(maximumOutput, limitName, limits.Window, budget, null, token));
                break;
            default:
                throw new ArgumentOutOfRangeException(nameof(codec));
        }
        return (gzip, budget.Work, checksummed);
    }
}
