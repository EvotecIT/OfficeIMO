using OfficeIMO.Archives.Compression;

namespace OfficeIMO.Archives;

/// <summary>Compresses and decompresses single streams: gzip, bzip2, xz, lzip, LZ4, Zstandard and Brotli in both
/// directions, and LZMA-alone and Unix compress for reading. Archives with entries are written by
/// <see cref="ArchiveWriter"/> and read by <see cref="ArchiveReader"/>.</summary>
/// <remarks>Encoding and decoding run on the calling thread. The asynchronous methods read the source and write the
/// destination asynchronously: <see cref="DecompressAsync"/> decodes into private staging storage (memory up to 8 MiB,
/// then a temporary file) and copies the result to the destination once the whole stream has been verified, while
/// <see cref="Decompress"/> writes output as it is decoded, so a failure there can leave partial output.</remarks>
public static class ArchiveCodec {
    private const int BufferSize = 81920;

    /// <summary>Compresses the source from its current position to its end. Both streams stay open.</summary>
    /// <param name="source">The bytes to compress.</param>
    /// <param name="destination">Receives the compressed stream.</param>
    /// <param name="method">GZip, BZip2, Xz, Lzip, Lz4, Zstandard or Brotli.</param>
    /// <param name="options">Level, gzip header fields, xz and Zstandard parts, the Zstandard seek table and progress.</param>
    /// <param name="cancellationToken">Cancels compression; the destination can then hold incomplete output.</param>
    /// <exception cref="NotSupportedException">The method cannot be written as a single stream.</exception>
    public static void Compress(Stream source, Stream destination, ArchiveCompression method, ArchiveCompressionOptions? options = null,
        CancellationToken cancellationToken = default) {
        CompressedInput.CheckStreams(source, destination);
        options ??= new ArchiveCompressionOptions();
        options.Check(method);
        Stream input = options.Progress == null ? source : new ArchiveProgressStream(source, options.Progress, leaveOpen: true);
        ArchiveCompressionLevel level = options.CompressionLevel;
        Compression.ZstandardDictionaryData? dictionary = options.DictionaryFor(method);
        switch (method) {
            case ArchiveCompression.GZip: GZipArchive.Compress(input, destination, GZip(options), cancellationToken); break;
            case ArchiveCompression.BZip2: BZip2Archive.Compress(input, destination, level, cancellationToken); break;
            case ArchiveCompression.Xz: XzArchive.Compress(input, destination, level, cancellationToken, options.Parts); break;
            case ArchiveCompression.Lzip: LzipArchive.Compress(input, destination, level, cancellationToken); break;
            case ArchiveCompression.Lz4: Lz4Archive.Compress(input, destination, level, cancellationToken); break;
            case ArchiveCompression.Zstandard: ZstandardArchive.Compress(input, destination, level, cancellationToken, options.Parts, dictionary); break;
            case ArchiveCompression.Brotli: BrotliArchive.Compress(input, destination, level, cancellationToken); break;
            default: throw Unwritable(method);
        }
        (input as ArchiveProgressStream)?.ReportFinal();
    }

    /// <summary>Compresses the source, reading and writing asynchronously.</summary>
    /// <inheritdoc cref="Compress(Stream, Stream, ArchiveCompression, ArchiveCompressionOptions?, CancellationToken)"/>
    public static async Task CompressAsync(Stream source, Stream destination, ArchiveCompression method,
        ArchiveCompressionOptions? options = null, CancellationToken cancellationToken = default) {
        CompressedInput.CheckStreams(source, destination);
        options ??= new ArchiveCompressionOptions();
        options.Check(method);
        using var output = new ArchiveOutputStream(destination, leaveOpen: true);
        output.BeginBuffering();
        var progress = options.Progress == null ? null : new ArchiveProgressStream(Stream.Null, options.Progress, leaveOpen: true);
        var buffer = new byte[BufferSize];
        Stream writer = CreateCompressionStreamCore(output, method, options, leaveOpen: true);
        try {
            int read;
            while ((read = await source.ReadAsync(buffer, 0, buffer.Length, cancellationToken).ConfigureAwait(false)) > 0) {
                cancellationToken.ThrowIfCancellationRequested();
                writer.Write(buffer, 0, read);
                progress?.Count(read);
                await output.DrainAsync(cancellationToken).ConfigureAwait(false);
            }
        } catch {
            // Disposing normally would encode everything still buffered, up to whole parts, before the failure surfaces.
            (writer as Compression.CompressionWriteStream)?.Abort();
            writer.Dispose();
            throw;
        }
        writer.Dispose();
        await output.DrainAsync(cancellationToken).ConfigureAwait(false);
        await destination.FlushAsync(cancellationToken).ConfigureAwait(false);
        progress?.ReportFinal();
    }

    /// <summary>Returns a stream that compresses everything written to it. Disposing it writes the end of the stream.</summary>
    /// <param name="destination">Receives the compressed stream. It can be nonseekable.</param>
    /// <param name="method">GZip, BZip2, Xz, Lzip, Lz4, Zstandard or Brotli.</param>
    /// <param name="options">Level, gzip header fields and <see cref="ArchiveCompressionOptions.LeaveOpen"/>. Progress is not reported through this stream.</param>
    /// <exception cref="NotSupportedException">The method cannot be written as a single stream.</exception>
    public static Stream CreateCompressionStream(Stream destination, ArchiveCompression method, ArchiveCompressionOptions? options = null) =>
        CreateCompressionStreamCore(destination, method, options, options?.LeaveOpen ?? true);

    private static Stream CreateCompressionStreamCore(Stream destination, ArchiveCompression method, ArchiveCompressionOptions? options, bool leaveOpen) {
        ArgumentNullException.ThrowIfNull(destination);
        if (!destination.CanWrite) throw new ArgumentException("A writable destination stream is required.", nameof(destination));
        options ??= new ArchiveCompressionOptions();
        options.Check(method);
        ArchiveCompressionLevel level = options.CompressionLevel;
        Compression.ZstandardDictionaryData? dictionary = options.DictionaryFor(method);
        return method switch {
            ArchiveCompression.GZip => GZipArchive.CreateWriter(destination, GZip(options), leaveOpen),
            ArchiveCompression.BZip2 => BZip2Archive.CreateWriter(destination, level, leaveOpen),
            ArchiveCompression.Xz => XzArchive.CreateWriter(destination, level, leaveOpen, options.Parts),
            ArchiveCompression.Lzip => LzipArchive.CreateWriter(destination, level, leaveOpen),
            ArchiveCompression.Lz4 => Lz4Archive.CreateWriter(destination, level, leaveOpen),
            ArchiveCompression.Zstandard => ZstandardArchive.CreateWriter(destination, level, leaveOpen, options.Parts, dictionary),
            ArchiveCompression.Brotli => BrotliArchive.CreateWriter(destination, level, leaveOpen),
            _ => throw Unwritable(method)
        };
    }

    /// <summary>Decompresses one stream, including concatenated members or frames, verifying every checksum the format
    /// carries. The source stays open; on success it is left at the end of the compressed data.</summary>
    /// <remarks>Input is bounded by <see cref="ArchiveDecompressionOptions.MaxInputBytes"/>; output by the smaller of
    /// <see cref="ArchiveDecompressionOptions.MaxEntryBytes"/> and <see cref="ArchiveDecompressionOptions.MaxExpandedBytes"/>.
    /// Decoder history is bounded by <see cref="ArchiveDecompressionOptions.MaxWindowBytes"/> and decode work by
    /// <see cref="ArchiveDecompressionOptions.MaxDecompressionWorkBytes"/>. Output is written as it is decoded, so a failure
    /// can leave a partial result in the destination. <paramref name="destination"/> must differ from <paramref name="source"/>.</remarks>
    /// <param name="source">The compressed stream, from its current position.</param>
    /// <param name="destination">Receives the decompressed bytes.</param>
    /// <param name="options">The method (detected when not set), limits, a Zstandard dictionary and progress.</param>
    /// <param name="cancellationToken">Cancels decompression.</param>
    /// <exception cref="OfficeInvalidFileException">The input is truncated, malformed or fails a check.</exception>
    /// <exception cref="OfficeLimitExceededException">A configured limit is exceeded.</exception>
    /// <exception cref="NotSupportedException">The method is not a single-stream method, cannot be detected, or the
    /// stream uses a feature the decoder does not support.</exception>
    public static ArchiveDecompressionResult Decompress(Stream source, Stream destination, ArchiveDecompressionOptions? options = null,
        CancellationToken cancellationToken = default) {
        CompressedInput.CheckStreams(source, destination);
        options ??= new ArchiveDecompressionOptions();
        Stream input = source;
        ArchiveCompression method;
        if (options.Method is { } named) {
            method = named;
        } else {
            // Detection reads only the signature. A nonseekable source replays it to the decoder, which admits the input once.
            var prefix = new byte[8];
            long start = source.CanSeek ? source.Position : 0;
            int length = 0, read;
            while (length < prefix.Length && (read = source.Read(prefix, length, prefix.Length - length)) > 0) length += read;
            if (source.CanSeek) source.Position = start;
            else input = new ArchiveForwardStream(source, prefix, length, long.MaxValue);
            method = Detect(prefix, length);
        }
        if (options.ZstandardDictionary != null && method != ArchiveCompression.Zstandard)
            throw new ArgumentException("A Zstandard dictionary applies to Zstandard streams only.", nameof(options));
        Stream output = options.Progress == null ? destination : new ArchiveProgressStream(destination, options.Progress, leaveOpen: true);
        ArchiveDecompressionResult result = Run(method, input, output, options, cancellationToken);
        (output as ArchiveProgressStream)?.ReportFinal();
        return result;
    }

    /// <summary>Decompresses one stream, reading and writing asynchronously. The destination receives output only after
    /// the whole stream decoded and verified.</summary>
    /// <inheritdoc cref="Decompress(Stream, Stream, ArchiveDecompressionOptions?, CancellationToken)"/>
    public static async Task<ArchiveDecompressionResult> DecompressAsync(Stream source, Stream destination,
        ArchiveDecompressionOptions? options = null, CancellationToken cancellationToken = default) {
        CompressedInput.CheckStreams(source, destination);
        options ??= new ArchiveDecompressionOptions();
        using var input = new ArchiveSpillStream();
        long limit = options.MaxInputBytes;
        var buffer = new byte[BufferSize];
        int read;
        while ((read = await source.ReadAsync(buffer, 0, buffer.Length, cancellationToken).ConfigureAwait(false)) > 0) {
            if (input.Length + read > limit) throw ArchiveLimits.Exceeded(nameof(ArchiveDecompressionOptions.MaxInputBytes), limit);
            input.Write(buffer, 0, read);
        }
        input.Position = 0;
        using var output = new ArchiveSpillStream();
        ArchiveDecompressionResult result = Decompress(input, output, options, cancellationToken);
        output.Position = 0;
        await output.CopyToAsync(destination, BufferSize, cancellationToken).ConfigureAwait(false);
        await destination.FlushAsync(cancellationToken).ConfigureAwait(false);
        return result;
    }

    private static ArchiveDecompressionResult Run(ArchiveCompression method, Stream source, Stream destination,
        ArchiveDecompressionOptions options, CancellationToken token) {
        switch (method) {
            case ArchiveCompression.GZip: {
                GZipReadResult r = GZipArchive.Decompress(source, destination, options, token);
                return new(method, r.Length, r.MemberCount, fileName: r.FileName, modificationTime: r.ModificationTime);
            }
            case ArchiveCompression.Xz: {
                XzReadResult r = XzArchive.Decompress(source, destination, options, token);
                return new(method, r.Length, r.StreamCount, blockCount: r.BlockCount, check: r.Check);
            }
            case ArchiveCompression.Lzip: {
                LzipReadResult r = LzipArchive.Decompress(source, destination, options, token);
                return new(method, r.Length, r.MemberCount);
            }
            case ArchiveCompression.Zstandard: {
                ZstandardReadResult r = options.ZstandardDictionary is { } dictionary
                    ? ZstandardArchive.DecompressWithDictionary(source, destination, dictionary, options, token)
                    : ZstandardArchive.Decompress(source, destination, options, token);
                return new(method, r.Length, r.FrameCount, r.SkippableFrameCount);
            }
            case ArchiveCompression.Lz4: {
                Lz4ReadResult r = Lz4Archive.Decompress(source, destination, options, token);
                return new(method, r.Length, r.FrameCount, r.SkippableFrameCount);
            }
            case ArchiveCompression.BZip2: return new(method, BZip2Archive.Decompress(source, destination, options, token));
            case ArchiveCompression.Brotli: return new(method, BrotliArchive.Decompress(source, destination, options, token));
            case ArchiveCompression.Lzma: return new(method, LzmaAloneArchive.Decompress(source, destination, options, token));
            case ArchiveCompression.UnixCompress: return new(method, UnixCompressArchive.Decompress(source, destination, options, token));
            default:
                throw new NotSupportedException(method + " is not a single-stream compression. Single streams can be gzip, bzip2, xz, "
                    + "lzip, LZ4, Zstandard, Brotli, LZMA-alone or Unix compress.");
        }
    }

    private static ArchiveCompression Detect(byte[] prefix, int length) {
        return StreamCodecs.Detect(prefix, length) switch {
            StreamCodec.GZip => ArchiveCompression.GZip,
            StreamCodec.BZip2 => ArchiveCompression.BZip2,
            StreamCodec.Xz => ArchiveCompression.Xz,
            StreamCodec.Lzip => ArchiveCompression.Lzip,
            StreamCodec.Lz4 => ArchiveCompression.Lz4,
            StreamCodec.Zstandard => ArchiveCompression.Zstandard,
            StreamCodec.UnixCompress => ArchiveCompression.UnixCompress,
            _ => throw new NotSupportedException("The stream's compression was not recognized. Brotli and LZMA-alone streams have "
                + "no signature; set ArchiveDecompressionOptions.Method for them.")
        };
    }

    private static GZipWriterOptions GZip(ArchiveCompressionOptions options) => new() {
        CompressionLevel = options.CompressionLevel, FileName = options.FileName, ModificationTime = options.ModificationTime
    };

    private static NotSupportedException Unwritable(ArchiveCompression method) =>
        new(method + " cannot be written as a single stream. Use GZip, BZip2, Xz, Lzip, Lz4, Zstandard or Brotli.");
}

/// <summary>Counts bytes passing through a stream and reports them about every megabyte.</summary>
internal sealed class ArchiveProgressStream : Stream {
    private const long Interval = 1024 * 1024;
    private readonly Stream _inner;
    private readonly IProgress<ArchiveProgress> _progress;
    private readonly bool _leaveOpen;
    private long _count, _reported;

    internal ArchiveProgressStream(Stream inner, IProgress<ArchiveProgress> progress, bool leaveOpen) {
        _inner = inner; _progress = progress; _leaveOpen = leaveOpen;
    }

    internal void Count(long bytes) {
        _count += bytes;
        if (_count - _reported >= Interval) {
            _reported = _count;
            _progress.Report(new ArchiveProgress(null, 0, null, _count, null));
        }
    }

    internal void ReportFinal() {
        _reported = _count;
        _progress.Report(new ArchiveProgress(null, 1, 1, _count, _count));
    }

    public override bool CanRead => _inner.CanRead;
    public override bool CanSeek => _inner.CanSeek;
    public override bool CanWrite => _inner.CanWrite;
    public override long Length => _inner.Length;
    public override long Position { get => _inner.Position; set => _inner.Position = value; }
    public override void Flush() => _inner.Flush();
    public override int Read(byte[] buffer, int offset, int count) {
        int read = _inner.Read(buffer, offset, count);
        Count(read);
        return read;
    }
    public override long Seek(long offset, SeekOrigin origin) => _inner.Seek(offset, origin);
    public override void SetLength(long value) => _inner.SetLength(value);
    public override void Write(byte[] buffer, int offset, int count) {
        _inner.Write(buffer, offset, count);
        Count(count);
    }
    protected override void Dispose(bool disposing) {
        if (disposing && !_leaveOpen) _inner.Dispose();
        base.Dispose(disposing);
    }
}
