using OfficeIMO.Core.Internal;
using System.Text;

namespace OfficeIMO.Csv;

public sealed partial class CsvDocument
{
    /// <summary>
    /// Saves the document to the specified path.
    /// </summary>
    /// <remarks>Without options, a <c>.tsv</c> or <c>.tab</c> path (optionally compressed) uses <see cref="CsvProfile.Tsv"/>.</remarks>
    public void Save(string path, CsvSaveOptions? options = null)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);

        options = ResolveSaveOptions(options, path);

        WritePath(path, options, writer => CsvWriter.Write(writer, this, options));
        FilePath = Path.GetFullPath(path);
    }

    private static void WritePath(string path, CsvSaveOptions options, Action<TextWriter> write)
    {
        string fullPath = Path.GetFullPath(path);
        CsvQuotingTextWriter.ValidateDialect(options);
        if (options.RefusesExistingFile && File.Exists(fullPath))
        {
            throw new IOException($"The file '{fullPath}' already exists.");
        }

        CsvCompressionType compressionType = CsvFile.ResolveCompression(options.CompressionType, fullPath);
        if (options.Append && compressionType != CsvCompressionType.None)
        {
            throw new NotSupportedException("Appending to compressed CSV files is not supported.");
        }

        OfficeFileCommit.EnsureTargetDirectory(fullPath);
        if (options.Append)
        {
            using var appendWriter = CsvFile.CreateTextWriter(fullPath, options, append: true, bufferSize: FileBufferSize);
            write(appendWriter);
            return;
        }

        string temporaryPath = OfficeFileCommit.CreateTemporaryPath(fullPath);
        try
        {
            using (var writer = CsvFile.CreateTextWriterForCompressionPath(
                       temporaryPath, fullPath, options, FileBufferSize))
            {
                write(writer);
            }

            OfficeFileCommit.CommitTemporaryFile(
                temporaryPath,
                fullPath,
                options.RefusesExistingFile
                    ? OfficeFileCommit.ConflictPolicy.FailIfExists
                    : OfficeFileCommit.ConflictPolicy.Replace);
            temporaryPath = string.Empty;
        }
        finally
        {
            OfficeFileCommit.DeleteIfExists(temporaryPath);
        }
    }

    /// <summary>Saves the document to a caller-owned writable stream.</summary>
    /// <remarks>
    /// Serialization completes before the destination is written. Successful saves replace and rewind
    /// seekable streams; non-seekable streams receive output at their current position. The destination stays open.
    /// </remarks>
    public void Save(Stream destination, CsvSaveOptions? options = null)
    {
        using var serialized = SerializeToMemoryStream(options);
        OfficeStreamWriter.WriteAllBytes(destination,
            new ArraySegment<byte>(serialized.GetBuffer(), 0, checked((int)serialized.Length)));
    }

    /// <summary>Asynchronously saves the document to a path.</summary>
    public async Task SaveAsync(string path, CsvSaveOptions? options = null, CancellationToken cancellationToken = default)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        options = ResolveSaveOptions(options, path);
        cancellationToken.ThrowIfCancellationRequested();
        string fullPath = Path.GetFullPath(path);
        CsvQuotingTextWriter.ValidateDialect(options);
        if (options.RefusesExistingFile && File.Exists(fullPath)) throw new IOException($"The file '{fullPath}' already exists.");
        CsvCompressionType compressionType = CsvFile.ResolveCompression(options.CompressionType, fullPath);

        if (options.Append)
        {
            if (compressionType != CsvCompressionType.None)
                throw new NotSupportedException("Appending to compressed CSV files is not supported.");
            OfficeFileCommit.EnsureTargetDirectory(fullPath);
            using var stream = new FileStream(fullPath, options.RefusesExistingFile ? FileMode.CreateNew : FileMode.OpenOrCreate, FileAccess.ReadWrite, FileShare.Read,
                FileBufferSize, FileOptions.Asynchronous);
            Encoding appendEncoding = options.Encoding ?? new UTF8Encoding(encoderShouldEmitUTF8Identifier: false);
            bool needsSeparator = CsvFile.NeedsAppendRecordSeparator(stream, appendEncoding);
            stream.Position = stream.Length;
            await SaveToStreamAsync(stream, CopySaveOptions(options, CsvCompressionType.None), cancellationToken,
                needsSeparator ? options.NewLine : null).ConfigureAwait(false);
            FilePath = fullPath;
            return;
        }

        await OfficeFileCommit.WriteAsync(fullPath,
            (stream, token) => SaveToStreamAsync(stream, CopySaveOptions(options, compressionType), token),
            options.RefusesExistingFile ? OfficeFileCommit.ConflictPolicy.FailIfExists : OfficeFileCommit.ConflictPolicy.Replace,
            cancellationToken).ConfigureAwait(false);
        FilePath = fullPath;
    }

    /// <summary>Asynchronously saves the document to a caller-owned writable stream.</summary>
    /// <remarks>
    /// Successful saves replace and rewind seekable streams. Non-seekable streams receive output at their
    /// current position. The destination stays open and can contain partial output if saving fails.
    /// </remarks>
    public Task SaveAsync(Stream destination, CsvSaveOptions? options = null, CancellationToken cancellationToken = default)
    {
        ArgumentNullException.ThrowIfNull(destination);
        cancellationToken.ThrowIfCancellationRequested();
        options = ResolveSaveOptions(options);
        if (options.Append || options.RefusesExistingFile)
            throw new ArgumentException("Append and FileConflict apply only to path saves.", nameof(options));
        return OfficeStreamWriter.WriteAsync(destination,
            (stream, token) => SaveToStreamAsync(stream, options, token), cancellationToken);
    }

    private async Task SaveToStreamAsync(Stream destination, CsvSaveOptions options, CancellationToken cancellationToken, string? initialSeparator = null)
    {
        using var guard = new CsvFile.AsyncWriteGuard(destination, cancellationToken);
        var writer = CsvFile.CreateTextWriter(guard, options, leaveOpen: true, FileBufferSize);
        try {
            await CsvWriter.WriteAsync(writer, this, options, cancellationToken, initialSeparator, guard.DrainAsync).ConfigureAwait(false);
#if NET8_0_OR_GREATER
            await writer.DisposeAsync().ConfigureAwait(false);
#else
            writer.Dispose();
#endif
            await guard.DrainAsync().ConfigureAwait(false);
            await guard.FlushAsync(cancellationToken).ConfigureAwait(false);
        } catch {
            guard.SuppressWrites = true;
            writer.Dispose();
            throw;
        }
    }

    /// <summary>Encodes the document using the selected CSV encoding and compression.</summary>
    public byte[] ToBytes(CsvSaveOptions? options = null)
    {
        using var stream = SerializeToMemoryStream(options);
        return stream.ToArray();
    }

    // Stage the complete artifact so serialization failures cannot overwrite a caller's existing document.
    private MemoryStream SerializeToMemoryStream(CsvSaveOptions? options)
    {
        options = ResolveSaveOptions(options);
        if (options.Append || options.RefusesExistingFile)
            throw new ArgumentException("Append and FileConflict apply only to path saves.", nameof(options));
        CsvCompressionType compressionType = options.CompressionType == CsvCompressionType.Auto
            ? CsvCompressionType.None
            : options.CompressionType;
        var serializationOptions = CopySaveOptions(options, compressionType);
        var stream = new MemoryStream();
        try
        {
            using (TextWriter writer = CsvFile.CreateTextWriter(stream, serializationOptions, leaveOpen: true, FileBufferSize))
            {
                CsvWriter.Write(writer, this, serializationOptions);
            }
            return stream;
        }
        catch
        {
            stream.Dispose();
            throw;
        }
    }

    private static CsvSaveOptions CopySaveOptions(CsvSaveOptions source, CsvCompressionType compressionType)
    {
        CsvSaveOptions copy = source.Clone();
        copy.CompressionType = compressionType;
        copy.Append = false;
        copy.FileConflict = OfficeFileConflictPolicy.Replace;
        return copy;
    }

    private CsvSaveOptions ResolveSaveOptions(CsvSaveOptions? options, string? path = null)
    {
        if (options is not null)
        {
            CsvSaveOptions resolved = CsvSaveOptions.Snapshot(options);
            // Unset dialect settings keep the dialect the document was loaded or created with.
            if (resolved.Delimiter is null && string.IsNullOrEmpty(resolved.DelimiterText))
            {
                resolved.Delimiter = _delimiter;
                resolved.DelimiterText = _delimiterText;
            }
            resolved.Culture ??= _culture;
            resolved.Encoding ??= _encoding;
            return resolved;
        }
        if (path is not null && CsvProfiles.IsTabSeparatedPath(path))
        {
            var tsv = CsvProfiles.CreateSaveOptions(CsvProfile.Tsv);
            tsv.Validate();
            tsv.Culture = _culture;
            // Keep an encoding chosen for the document (WithEncoding or a non-default load encoding).
            if (_encoding is not UTF8Encoding || _encoding.GetPreamble().Length != 0) tsv.Encoding = _encoding;
            tsv.EscapeMode = _unquotedEscapeMode ?? CsvEscapeMode.None;
            return tsv;
        }

        return new CsvSaveOptions
        {
            Delimiter = _delimiter,
            DelimiterText = _delimiterText,
            Culture = _culture,
            Encoding = _encoding,
            // A document read with quotes as data saves in the same unquoted dialect.
            QuoteMode = _unquotedEscapeMode is null ? CsvQuoteMode.AsNeeded : CsvQuoteMode.Never,
            EscapeMode = _unquotedEscapeMode ?? CsvEscapeMode.None
        };
    }

}
