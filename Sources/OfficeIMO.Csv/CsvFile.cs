using OfficeIMO.Core.Internal;
using OfficeIMO.Compression;
using System.IO.Compression;
using System.Text;

namespace OfficeIMO.Csv;

/// <summary>
/// Opens CSV file readers and writers with OfficeIMO CSV encoding and compression options.
/// </summary>
internal static partial class CsvFile
{
    /// <summary>
    /// Opens a text reader for a CSV file, applying compression from the supplied options or file extension.
    /// </summary>
    internal static TextReader OpenTextReader(string path, CsvParsingSettings? options = null, int bufferSize = 256 * 1024)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);

        options ??= new CsvParsingSettings();
        var encoding = options.Encoding ?? new UTF8Encoding(encoderShouldEmitUTF8Identifier: false);
        var stream = OpenReadStream(path, options, bufferSize, useAsync: false);
        return new StreamReader(new CsvBomReadStream(stream), encoding, detectEncodingFromByteOrderMarks: options.DetectEncodingFromByteOrderMarks, bufferSize: bufferSize);
    }

    internal static TextReader OpenTextReaderForAsyncRead(string path, CsvParsingSettings options,
        int bufferSize = 256 * 1024, int? largeFileBufferSize = null)
    {
        var encoding = options.Encoding ?? new UTF8Encoding(encoderShouldEmitUTF8Identifier: false);
        int fileBufferSize = largeFileBufferSize is { } largeBufferSize
            ? GetOwnedFileBufferSize(path, bufferSize, largeBufferSize)
            : bufferSize;
        var stream = OpenReadStream(path, options, fileBufferSize, useAsync: true);
        return new StreamReader(new CsvBomReadStream(stream), encoding, detectEncodingFromByteOrderMarks: options.DetectEncodingFromByteOrderMarks, bufferSize: bufferSize);
    }

    private static int GetOwnedFileBufferSize(string path, int bufferSize, int largeBufferSize)
    {
        // Raw file length is only a buffering hint, including for compressed files.
        // A changed or unavailable length must not replace the normal file-open error.
        const long largeFileThreshold = 32L * 1024 * 1024;
        try
        {
            return new FileInfo(path).Length >= largeFileThreshold ? largeBufferSize : bufferSize;
        }
        catch (Exception exception) when (exception is IOException || exception is UnauthorizedAccessException ||
            exception is ArgumentException || exception is NotSupportedException || exception is System.Security.SecurityException)
        {
            return bufferSize;
        }
    }

    internal static TextReader OpenTextReader(Stream source, CsvParsingSettings options, bool leaveOpen, int bufferSize = 256 * 1024)
    {
        Stream input = OpenReadStream(source, options, leaveOpen);
        var encoding = options.Encoding ?? new UTF8Encoding(encoderShouldEmitUTF8Identifier: false);
        return new StreamReader(
            new CsvBomReadStream(input),
            encoding,
            detectEncodingFromByteOrderMarks: options.DetectEncodingFromByteOrderMarks,
            bufferSize,
            leaveOpen: false);
    }

    /// <summary>
    /// Applies the same input bounds and ownership to byte and text readers over a supplied stream.
    /// </summary>
    internal static Stream OpenReadStream(Stream source, CsvParsingSettings options, bool leaveOpen)
    {
        ArgumentNullException.ThrowIfNull(source);
        if (!source.CanRead) throw new ArgumentException("Source stream must be readable.", nameof(source));

        CsvCompressionType compressionType = options.CompressionType == CsvCompressionType.Auto
            ? CsvCompressionType.None
            : options.CompressionType;
        EnsureCompressionSupported(compressionType);
        ValidateMaxDecompressedBytes(options);
        ValidateMaxInputBytes(options);

        long limit = options.EffectiveInputLimit;
        if (source.CanSeek && source.Length - source.Position > limit)
        {
            throw SizeLimit(nameof(CsvLoadOptions.MaxInputBytes), limit);
        }

        var boundedSource = new CsvBoundedReadStream(source, limit, nameof(CsvLoadOptions.MaxInputBytes), leaveOpen);
        return OpenDecompressed(boundedSource, compressionType, options);
    }

    /// <summary>
    /// Creates a text writer for a CSV file, applying compression from the supplied options or file extension.
    /// </summary>
    internal static TextWriter CreateTextWriter(string path, CsvSaveOptions? options = null, bool append = false, int bufferSize = 256 * 1024)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);

        options = CsvSaveOptions.Snapshot(options);
        CsvQuotingTextWriter.ValidateDialect(options);
        if (append)
        {
            return CreateAppendTextWriter(path, options, bufferSize);
        }
        var encoding = OutputEncoding(options);
        CsvCompressionType compressionType = ResolveCompression(options.CompressionType, path);
        EnsureCompressionSupported(compressionType);
        EnsureCompressionLevelSupported(compressionType, options.CompressionLevel);
        // The text writer hands over full buffers; only a compressor writes small blocks.
        var staged = new CsvStagedFileStream(path, options, compressionType == CsvCompressionType.None ? 1 : bufferSize);
        Stream stream = WrapWriteStream(staged, compressionType, options.CompressionLevel);
        return CreateBufferedTextWriter(stream, encoding, bufferSize, leaveOpen: false, staged.TextCompleted);
    }

    internal static TextWriter CreateTextWriterForCompressionPath(
        string writePath,
        string compressionPath,
        CsvSaveOptions options,
        int bufferSize = 256 * 1024)
    {
        var encoding = OutputEncoding(options);
        var stream = CreateWriteStream(writePath, ResolveCompression(options.CompressionType, compressionPath), options.CompressionLevel, append: false, bufferSize, options.MaxOutputBytes);
        return CreateBufferedTextWriter(stream, encoding, bufferSize, leaveOpen: false);
    }

    internal static TextWriter CreateTextWriter(
        Stream destination,
        CsvSaveOptions options,
        bool leaveOpen,
        int bufferSize = 256 * 1024)
    {
        ArgumentNullException.ThrowIfNull(destination);
        CsvQuotingTextWriter.ValidateDialect(options);
        if (!destination.CanWrite) throw new ArgumentException("Destination stream must be writable.", nameof(destination));
        var compressionType = options.CompressionType == CsvCompressionType.Auto
            ? CsvCompressionType.None
            : options.CompressionType;
        EnsureCompressionSupported(compressionType);
        EnsureCompressionLevelSupported(compressionType, options.CompressionLevel);
        var encoding = OutputEncoding(options);
        // A compressed member starts its own text, so it keeps the preamble wherever it begins.
        if (compressionType == CsvCompressionType.None) encoding = EncodingAt(destination, encoding);
        // The limited stream never closes the destination when leaveOpen is set; it closes it otherwise.
        Stream limited = new OfficeLimitedWriteStream(destination, options.MaxOutputBytes, leaveOpen);
        Stream output = WrapWriteStream(limited, compressionType, options.CompressionLevel, leaveOpen: false);
        return CreateBufferedTextWriter(output, encoding, bufferSize, leaveOpen: false);
    }

    /// <summary>
    /// The encoding a write uses. Under <see cref="OfficeLossPolicy.Fail"/> a character it cannot represent throws instead of
    /// becoming a replacement character.
    /// </summary>
    internal static Encoding OutputEncoding(CsvSaveOptions options)
    {
        Encoding encoding = options.Encoding ?? new UTF8Encoding(encoderShouldEmitUTF8Identifier: false);
        if (options.LossPolicy != OfficeLossPolicy.Fail || encoding.EncoderFallback is EncoderExceptionFallback) return encoding;
        encoding = (Encoding)encoding.Clone();
        encoding.EncoderFallback = EncoderFallback.ExceptionFallback;
        return encoding;
    }

    private static TextWriter CreateBufferedTextWriter(Stream stream, Encoding encoding, int bufferSize, bool leaveOpen, Action? completed = null)
    {
        if (encoding is UTF8Encoding && encoding.GetPreamble().Length == 0)
        {
            return new PooledUtf8TextWriter(stream, encoding, bufferSize, leaveOpen) { Completed = completed };
        }

        return completed == null
            ? new StreamWriter(stream, encoding, bufferSize, leaveOpen)
            : new CompletingStreamWriter(stream, encoding, bufferSize) { Completed = completed };
    }

    /// <summary>Keeps a writer that closes after a failure from publishing its file.</summary>
    internal static void Abandon(TextWriter writer)
    {
        if (writer is PooledUtf8TextWriter pooled) pooled.Completed = null;
        else if (writer is CompletingStreamWriter completing) completing.Completed = null;
    }

    /// <summary>
    /// Reports when all text is encoded and flushed, before it closes the stream it owns. A write that failed is never reported,
    /// even when the rest of the text can still be flushed.
    /// </summary>
    private sealed class CompletingStreamWriter : StreamWriter
    {
        private readonly Stream _stream;

        internal CompletingStreamWriter(Stream stream, Encoding encoding, int bufferSize)
            : base(stream, encoding, bufferSize, leaveOpen: true) => _stream = stream;

        internal Action? Completed { get; set; }

        public override void Write(char value)
        {
            try { base.Write(value); } catch { Completed = null; throw; }
        }

        public override void Write(char[] buffer, int index, int count)
        {
            try { base.Write(buffer, index, count); } catch { Completed = null; throw; }
        }

        public override void Write(string? value)
        {
            try { base.Write(value); } catch { Completed = null; throw; }
        }

        public override void WriteLine(string? value)
        {
            try { base.WriteLine(value); } catch { Completed = null; throw; }
        }

#if NET6_0_OR_GREATER
        public override void Write(ReadOnlySpan<char> buffer)
        {
            try { base.Write(buffer); } catch { Completed = null; throw; }
        }

        public override void WriteLine(ReadOnlySpan<char> buffer)
        {
            try { base.WriteLine(buffer); } catch { Completed = null; throw; }
        }
#endif

        public override void Flush()
        {
            try { base.Flush(); } catch { Completed = null; throw; }
        }

        protected override void Dispose(bool disposing)
        {
            try
            {
                base.Dispose(disposing);
                if (disposing) Completed?.Invoke();
            }
            finally
            {
                if (disposing) _stream.Dispose();
            }
        }
    }

    /// <summary>
    /// Resolves an explicit or extension-inferred compression type for a CSV path.
    /// </summary>
    internal static CsvCompressionType ResolveCompression(CsvCompressionType compressionType, string path)
    {
        if (compressionType != CsvCompressionType.Auto)
        {
            return compressionType;
        }

        var extension = Path.GetExtension(path);
        if (string.Equals(extension, ".gz", StringComparison.OrdinalIgnoreCase) ||
            string.Equals(extension, ".gzip", StringComparison.OrdinalIgnoreCase))
        {
            return CsvCompressionType.GZip;
        }

        if (string.Equals(extension, ".deflate", StringComparison.OrdinalIgnoreCase))
        {
            return CsvCompressionType.Deflate;
        }

        if (string.Equals(extension, ".br", StringComparison.OrdinalIgnoreCase) ||
            string.Equals(extension, ".brotli", StringComparison.OrdinalIgnoreCase))
        {
            return CsvCompressionType.Brotli;
        }

        if (string.Equals(extension, ".zlib", StringComparison.OrdinalIgnoreCase))
        {
            return CsvCompressionType.ZLib;
        }

        return CsvCompressionType.None;
    }

    internal static Stream OpenReadStream(string path, CsvParsingSettings options, int bufferSize, bool useAsync)
    {
        var compressionType = ResolveCompression(options.CompressionType, path);
        EnsureCompressionSupported(compressionType);
        ValidateMaxDecompressedBytes(options);
        ValidateMaxInputBytes(options);

        FileOptions fileOptions = FileOptions.SequentialScan;
        if (useAsync)
        {
            fileOptions |= FileOptions.Asynchronous;
        }

        var fileStream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read, bufferSize, fileOptions);
        return OpenDecompressed(new CsvBoundedReadStream(fileStream, options.EffectiveInputLimit, nameof(CsvLoadOptions.MaxInputBytes), leaveOpen: false),
            compressionType, options);
    }

    private static Stream OpenDecompressed(CsvBoundedReadStream source, CsvCompressionType compressionType, CsvParsingSettings options)
    {
        Stream input = WrapReadStream(source, compressionType, leaveOpen: false, options.CancellationToken);
        return compressionType != CsvCompressionType.None && options.MaxDecompressedBytes is { } maxBytesLimit
            ? new CsvBoundedReadStream(input, maxBytesLimit, nameof(CsvLoadOptions.MaxDecompressedBytes), leaveOpen: false,
                options.DecompressedLimitGrows ? source : null)
            : input;
    }

    internal const string LimitOwner = "csv";

    internal static OfficeLimitExceededException SizeLimit(string limitName, long limit) =>
        new(LimitOwner, limitName, limit, message: $"CSV data exceeds the configured maximum size ({limit} bytes).");

    private static void ValidateMaxInputBytes(CsvParsingSettings options)
    {
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(options.MaxInputBytes, nameof(options.MaxInputBytes));
    }

    private static Stream CreateWriteStream(string path, CsvCompressionType compressionType, CompressionLevel compressionLevel, bool append, int bufferSize, long maxOutputBytes)
    {
        EnsureCompressionSupported(compressionType);
        EnsureCompressionLevelSupported(compressionType, compressionLevel);
        if (append && compressionType != CsvCompressionType.None)
        {
            throw new NotSupportedException("Appending to compressed CSV files is not supported.");
        }

        var mode = append ? FileMode.Append : FileMode.Create;
        var fileStream = new FileStream(path, mode, FileAccess.Write, FileShare.Read, bufferSize, FileOptions.SequentialScan);
        return WrapOwnedWriteStream(fileStream, compressionType, compressionLevel, maxOutputBytes);
    }

    private static Stream WrapOwnedWriteStream(FileStream fileStream, CsvCompressionType compressionType, CompressionLevel compressionLevel, long maxOutputBytes)
    {
        try
        {
            return WrapWriteStream(new OfficeLimitedWriteStream(fileStream, maxOutputBytes, leaveOpen: false), compressionType, compressionLevel);
        }
        catch
        {
            fileStream.Dispose();
            throw;
        }
    }

    private static Stream WrapReadStream(Stream stream, CsvCompressionType compressionType, bool leaveOpen,
        CancellationToken cancellationToken) =>
        compressionType switch
        {
            CsvCompressionType.None => stream,
            CsvCompressionType.GZip => new GZipStream(stream, CompressionMode.Decompress, leaveOpen),
            CsvCompressionType.Deflate => new DeflateStream(stream, CompressionMode.Decompress, leaveOpen),
#if NET8_0_OR_GREATER
            CsvCompressionType.Brotli => new BrotliStream(stream, CompressionMode.Decompress, leaveOpen),
            CsvCompressionType.ZLib => new ZLibStream(stream, CompressionMode.Decompress, leaveOpen),
#else
            CsvCompressionType.Brotli => new ManagedBrotliReadStream(stream, long.MaxValue, leaveOpen: leaveOpen, cancellationToken: cancellationToken),
            CsvCompressionType.ZLib => throw new PlatformNotSupportedException("ZLib CSV compression requires a .NET runtime that supports ZLibStream."),
#endif
            _ => throw new ArgumentOutOfRangeException(nameof(compressionType), compressionType, "Unsupported CSV compression type.")
        };

    private static void ValidateMaxDecompressedBytes(CsvParsingSettings options)
    {
        if (options.MaxDecompressedBytes is { } maxBytes && maxBytes < 0)
        {
            throw new ArgumentOutOfRangeException(nameof(options), "MaxDecompressedBytes cannot be negative.");
        }
    }

    private static Stream WrapWriteStream(Stream stream, CsvCompressionType compressionType, CompressionLevel compressionLevel) =>
        WrapWriteStream(stream, compressionType, compressionLevel, leaveOpen: false);

    private static Stream WrapWriteStream(Stream stream, CsvCompressionType compressionType, CompressionLevel compressionLevel, bool leaveOpen) =>
        compressionType switch
        {
            CsvCompressionType.None => stream,
            CsvCompressionType.GZip => new GZipStream(stream, compressionLevel, leaveOpen),
            CsvCompressionType.Deflate => new DeflateStream(stream, compressionLevel, leaveOpen),
#if NET8_0_OR_GREATER
            CsvCompressionType.Brotli => new BrotliStream(stream, compressionLevel, leaveOpen),
            CsvCompressionType.ZLib => new ZLibStream(stream, compressionLevel, leaveOpen),
#else
            CsvCompressionType.Brotli => new ManagedBrotliWriteStream(stream, BrotliLevel(compressionLevel), leaveOpen),
            CsvCompressionType.ZLib => throw new PlatformNotSupportedException("ZLib CSV compression requires a .NET runtime that supports ZLibStream."),
#endif
            _ => throw new ArgumentOutOfRangeException(nameof(compressionType), compressionType, "Unsupported CSV compression type.")
        };

#if !NET8_0_OR_GREATER
    private static ManagedBrotliLevel BrotliLevel(CompressionLevel level) => level switch
    {
        CompressionLevel.NoCompression => ManagedBrotliLevel.Store,
        CompressionLevel.Fastest => ManagedBrotliLevel.Fastest,
        CompressionLevel.Optimal => ManagedBrotliLevel.Default,
        // SmallestSize is available when a netstandard consumer runs on a newer runtime.
        (CompressionLevel)3 => ManagedBrotliLevel.Smallest,
        _ => throw new ArgumentOutOfRangeException(nameof(level))
    };
#endif

    private static void EnsureCompressionLevelSupported(CsvCompressionType compressionType, CompressionLevel compressionLevel)
    {
        if (compressionType == CsvCompressionType.None)
        {
            return;
        }

        if (!Enum.IsDefined(typeof(CompressionLevel), compressionLevel))
        {
            throw new ArgumentOutOfRangeException(nameof(compressionLevel), compressionLevel, "Unsupported CSV compression level.");
        }
    }

    private static void EnsureCompressionSupported(CsvCompressionType compressionType)
    {
        switch (compressionType)
        {
            case CsvCompressionType.None:
            case CsvCompressionType.GZip:
            case CsvCompressionType.Deflate:
            case CsvCompressionType.Brotli:
                return;
#if NET8_0_OR_GREATER
            case CsvCompressionType.ZLib:
                return;
#else
            case CsvCompressionType.ZLib:
                throw new PlatformNotSupportedException("ZLib CSV compression requires a .NET runtime that supports ZLibStream.");
#endif
            default:
                throw new ArgumentOutOfRangeException(nameof(compressionType), compressionType, "Unsupported CSV compression type.");
        }
    }

    private sealed class CsvBoundedReadStream : Stream
    {
        private readonly Stream _inner;
        private readonly long _maxBytes;
        private readonly string _limitName;
        private readonly bool _leaveOpen;
        // The compressed bytes behind this stream, when its limit grows with them. CSV data rarely packs more than 50 times.
        private readonly CsvBoundedReadStream? _compressed;
        private const long OrdinaryExpansion = 200;
        private long _bytesRead;

        public CsvBoundedReadStream(Stream inner, long maxBytes, string limitName, bool leaveOpen, CsvBoundedReadStream? compressed = null)
        {
            _inner = inner ?? throw new ArgumentNullException(nameof(inner));
            _maxBytes = maxBytes;
            _limitName = limitName;
            _leaveOpen = leaveOpen;
            _compressed = compressed;
        }

        public override bool CanRead => _inner.CanRead;
        public override bool CanSeek => false;
        public override bool CanWrite => false;
        public override long Length => throw new NotSupportedException();

        public override long Position
        {
            get => throw new NotSupportedException();
            set => throw new NotSupportedException();
        }

        public override void Flush() => _inner.Flush();

        public override int Read(byte[] buffer, int offset, int count)
        {
            var read = _inner.Read(buffer, offset, count);
            RecordBytesRead(read);
            return read;
        }

        public override async Task<int> ReadAsync(byte[] buffer, int offset, int count, CancellationToken cancellationToken)
        {
            int read = await _inner.ReadAsync(buffer, offset, count, cancellationToken).ConfigureAwait(false);
            RecordBytesRead(read);
            return read;
        }

#if NET8_0_OR_GREATER
        // The reader consumes each ValueTask once; pooling keeps input-limit accounting
        // on the same async read without allocating a wrapper for every buffer refill.
        [System.Runtime.CompilerServices.AsyncMethodBuilder(typeof(System.Runtime.CompilerServices.PoolingAsyncValueTaskMethodBuilder<>))]
        public override async ValueTask<int> ReadAsync(Memory<byte> buffer, CancellationToken cancellationToken = default)
        {
            int read = await _inner.ReadAsync(buffer, cancellationToken).ConfigureAwait(false);
            RecordBytesRead(read);
            return read;
        }
#endif

        private void RecordBytesRead(int count)
        {
            _bytesRead += count;
            if (_bytesRead > _maxBytes && (_compressed is null || _bytesRead > _compressed._bytesRead * OrdinaryExpansion))
            {
                throw SizeLimit(_limitName, _compressed is null ? _maxBytes : Math.Max(_maxBytes, _compressed._bytesRead * OrdinaryExpansion));
            }
        }

        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();

        public override void SetLength(long value) => throw new NotSupportedException();

        public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();

        protected override void Dispose(bool disposing)
        {
            if (disposing && !_leaveOpen)
            {
                _inner.Dispose();
            }

            base.Dispose(disposing);
        }
    }
}
