using OfficeIMO.Core.Internal;
namespace OfficeIMO.Email;

public sealed partial class EmailDocument {
    /// <summary>
    /// Loads one EML, MSG, OFT, or TNEF artifact with the default bounded policy.
    /// Use <see cref="EmailDocumentReader"/> when the caller also needs structured diagnostics.
    /// </summary>
    public static EmailDocument Load(string filePath, EmailReaderOptions? options = null,
        CancellationToken cancellationToken = default) =>
        GetDocumentOrThrow(new EmailDocumentReader(options ?? EmailReaderOptions.Default)
            .ReadDocument(filePath, cancellationToken));

    /// <summary>
    /// Loads one EML, MSG, or TNEF artifact from memory. Use a source-name reader overload when bytes represent OFT.
    /// Use <see cref="EmailDocumentReader"/> when the caller also needs structured diagnostics.
    /// </summary>
    public static EmailDocument Load(byte[] data, EmailReaderOptions? options = null,
        CancellationToken cancellationToken = default) =>
        GetDocumentOrThrow(new EmailDocumentReader(options ?? EmailReaderOptions.Default)
            .ReadDocument(data, cancellationToken));

    /// <summary>
    /// Loads one EML, MSG, or TNEF artifact without closing the stream. Seekable streams are read from the beginning
    /// and restored to their original position; non-seekable streams are read forward from their current position.
    /// Use <see cref="EmailDocumentReader"/> when the caller also needs structured diagnostics.
    /// </summary>
    public static EmailDocument Load(Stream stream, EmailReaderOptions? options = null,
        CancellationToken cancellationToken = default) =>
        GetDocumentOrThrow(new EmailDocumentReader(options ?? EmailReaderOptions.Default)
            .ReadDocument(stream, cancellationToken));

    /// <summary>Asynchronously loads one EML, MSG, or TNEF artifact with the default bounded policy.</summary>
    public static async Task<EmailDocument> LoadAsync(string filePath, EmailReaderOptions? options = null,
        CancellationToken cancellationToken = default) {
        EmailReadResult result = await new EmailDocumentReader(options ?? EmailReaderOptions.Default)
            .ReadDocumentAsync(filePath, cancellationToken).ConfigureAwait(false);
        return GetDocumentOrThrow(result);
    }

    /// <summary>
    /// Asynchronously loads an artifact without closing the stream. Seekable streams are read from the beginning
    /// and restored to their original position; non-seekable streams are read forward.
    /// </summary>
    public static async Task<EmailDocument> LoadAsync(Stream stream, EmailReaderOptions? options = null,
        CancellationToken cancellationToken = default) {
        EmailReadResult result = await new EmailDocumentReader(options ?? EmailReaderOptions.Default)
            .ReadDocumentAsync(stream, cancellationToken).ConfigureAwait(false);
        return GetDocumentOrThrow(result);
    }

    /// <summary>
    /// Saves the document as EML, MSG, OFT, or TNEF, inferred from the destination filename. The file is replaced only after the
    /// message was written completely; <see cref="OfficeOutputOptions.FileConflict"/> refuses to replace an existing file.
    /// </summary>
    public EmailWriteResult Save(string filePath, EmailWriterOptions? options = null) =>
        Save(filePath, InferOutputFormat(filePath), options);

    /// <summary>Saves the document in the explicitly selected artifact format.</summary>
    public EmailWriteResult Save(string filePath, EmailFileFormat format, EmailWriterOptions? options = null) {
        ArgumentNullException.ThrowIfNull(filePath);
        EmailWriterOptions effective = PrepareSave(options, out IProgress<OfficeProgress>? progress);
        OfficeFileCommit.ConflictPolicy conflict = OfficeFileCommit.ForSave(effective.FileConflict, nameof(effective.FileConflict), filePath);
        string stagingPath = string.Empty;
        try {
            EmailWriteResult result;
            using (FileStream staging = OfficeFileCommit.CreateTemporaryFile(
                       filePath, FileOptions.SequentialScan, out stagingPath)) {
                result = new EmailDocumentWriter(effective).Write(this, staging, format);
                EnsureWriteSucceeded(result);
            }
            OfficeFileCommit.CommitTemporaryFile(stagingPath, filePath, conflict);
            stagingPath = string.Empty;
            return Completed(result, progress, Path.GetFullPath(filePath));
        } finally {
            DeleteStagedFile(stagingPath);
        }
    }

    /// <summary>Saves the document to a stream without closing it.</summary>
    public EmailWriteResult Save(Stream stream, EmailFileFormat format = EmailFileFormat.Eml,
        EmailWriterOptions? options = null) {
        ArgumentNullException.ThrowIfNull(stream);
        if (!stream.CanWrite) throw new ArgumentException("The stream must be writable.", nameof(stream));
        EmailWriterOptions effective = PrepareSave(options, out IProgress<OfficeProgress>? progress);
        using FileStream staging = OfficeTemporaryFile.Create(
            "officeimo-email-write-", ".tmp", FileOptions.SequentialScan, out _);
        EmailWriteResult result = new EmailDocumentWriter(effective).Write(this, staging, format);
        EnsureWriteSucceeded(result);
        OfficeStreamWriter.Write(stream, output => CopyStagedOutput(staging, output));
        return Completed(result, progress);
    }

    /// <summary>Asynchronously saves the document, inferring the format from the destination filename.</summary>
    public Task<EmailWriteResult> SaveAsync(string filePath, EmailWriterOptions? options = null,
        CancellationToken cancellationToken = default) =>
        SaveAsync(filePath, InferOutputFormat(filePath), options, cancellationToken);

    /// <summary>Asynchronously saves the document in the explicitly selected artifact format.</summary>
    public async Task<EmailWriteResult> SaveAsync(string filePath, EmailFileFormat format,
        EmailWriterOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(filePath);
        EmailWriterOptions effective = PrepareSave(options, out IProgress<OfficeProgress>? progress);
        OfficeFileCommit.ConflictPolicy conflict = OfficeFileCommit.ForSave(effective.FileConflict, nameof(effective.FileConflict), filePath);
        cancellationToken.ThrowIfCancellationRequested();
        string stagingPath = string.Empty;
        try {
            EmailWriteResult result;
            using (FileStream staging = OfficeFileCommit.CreateTemporaryFile(
                       filePath, FileOptions.Asynchronous | FileOptions.SequentialScan, out stagingPath)) {
                result = await new EmailDocumentWriter(effective).WriteAsync(this, staging, format, cancellationToken)
                    .ConfigureAwait(false);
                EnsureWriteSucceeded(result);
            }
            cancellationToken.ThrowIfCancellationRequested();
            OfficeFileCommit.CommitTemporaryFile(stagingPath, filePath, conflict);
            stagingPath = string.Empty;
            return Completed(result, progress, Path.GetFullPath(filePath));
        } finally {
            DeleteStagedFile(stagingPath);
        }
    }

    /// <summary>Asynchronously saves the document to a stream without closing it.</summary>
    public async Task<EmailWriteResult> SaveAsync(Stream stream, EmailFileFormat format = EmailFileFormat.Eml,
        EmailWriterOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(stream);
        if (!stream.CanWrite) throw new ArgumentException("The stream must be writable.", nameof(stream));
        EmailWriterOptions effective = PrepareSave(options, out IProgress<OfficeProgress>? progress);
        cancellationToken.ThrowIfCancellationRequested();
        using FileStream staging = OfficeTemporaryFile.Create(
            "officeimo-email-write-", ".tmp",
            FileOptions.Asynchronous | FileOptions.SequentialScan, out _);
        EmailWriteResult result = await new EmailDocumentWriter(effective).WriteAsync(this, staging, format, cancellationToken)
            .ConfigureAwait(false);
        EnsureWriteSucceeded(result);
        await OfficeStreamWriter.WriteAsync(stream,
            (output, token) => CopyStagedOutputAsync(staging, output, token), cancellationToken)
            .ConfigureAwait(false);
        return Completed(result, progress);
    }

    /// <summary>Serializes the document to memory.</summary>
    public byte[] ToBytes(EmailFileFormat format = EmailFileFormat.Eml, EmailWriterOptions? options = null) {
        EmailDocumentWriter writer = new EmailDocumentWriter(options ?? new EmailWriterOptions());
        byte[] data = writer.ToBytes(this, format, out EmailWriteResult result);
        EnsureWriteSucceeded(result);
        return data;
    }

    /// <summary>Serializes the document to a new writable memory stream positioned at the beginning.</summary>
    public MemoryStream ToStream(EmailFileFormat format = EmailFileFormat.Eml, EmailWriterOptions? options = null) =>
        new MemoryStream(ToBytes(format, options));

    // The writer fills a staging file here, so the save reports completion itself once the destination holds the message.
    private static EmailWriterOptions PrepareSave(EmailWriterOptions? options, out IProgress<OfficeProgress>? progress) {
        EmailWriterOptions effective = EmailWriterOptions.Snapshot(options);
        progress = effective.Progress;
        effective.Progress = null;
        return effective;
    }

    private static EmailWriteResult Completed(EmailWriteResult result, IProgress<OfficeProgress>? progress, string? path = null) {
        progress?.Report(new OfficeProgress(OfficeProgressStage.Completed, 1, 1, destinationPath: path, completedBytes: result.BytesWritten));
        return result;
    }

    private static EmailDocument GetDocumentOrThrow(EmailReadResult result) {
        if (!result.HasErrors) return result.Document;
        throw CreateDiagnosticException("The email artifact could not be loaded", result.Diagnostics);
    }

    private static void EnsureWriteSucceeded(EmailWriteResult result) {
        if (result.HasErrors) {
            throw CreateDiagnosticException("The email artifact could not be saved", result.Diagnostics);
        }
    }

    private static InvalidDataException CreateDiagnosticException(string message,
        IReadOnlyList<EmailDiagnostic> diagnostics) {
        foreach (EmailDiagnostic diagnostic in diagnostics) {
            if (diagnostic.Severity == EmailDiagnosticSeverity.Error) {
                return new InvalidDataException(string.Concat(message, ": ", diagnostic.Code, ": ", diagnostic.Message));
            }
        }
        return new InvalidDataException(message + ".");
    }

    private static void DeleteStagedFile(string path) {
        if (string.IsNullOrEmpty(path)) return;
        try { File.Delete(path); }
        catch (IOException) { }
        catch (UnauthorizedAccessException) { }
    }

    private static void CopyStagedOutput(Stream source, Stream destination) {
        source.Position = 0;
        var buffer = new byte[81920];
        while (true) {
            int read = source.Read(buffer, 0, buffer.Length);
            if (read == 0) return;
            destination.Write(buffer, 0, read);
        }
    }

    private static async Task CopyStagedOutputAsync(Stream source, Stream destination,
        CancellationToken cancellationToken) {
        source.Position = 0;
        var buffer = new byte[81920];
        while (true) {
            int read = await source.ReadAsync(buffer, 0, buffer.Length, cancellationToken)
                .ConfigureAwait(false);
            if (read == 0) return;
            await destination.WriteAsync(buffer, 0, read, cancellationToken).ConfigureAwait(false);
        }
    }

    private static EmailFileFormat InferOutputFormat(string filePath) {
        ArgumentNullException.ThrowIfNull(filePath);
        string fileName = Path.GetFileName(filePath);
        string extension = Path.GetExtension(fileName);
        if (extension.Equals(".eml", StringComparison.OrdinalIgnoreCase) ||
            extension.Equals(".mime", StringComparison.OrdinalIgnoreCase)) {
            return EmailFileFormat.Eml;
        }
        if (extension.Equals(".msg", StringComparison.OrdinalIgnoreCase)) return EmailFileFormat.OutlookMsg;
        if (extension.Equals(".oft", StringComparison.OrdinalIgnoreCase)) return EmailFileFormat.OutlookTemplate;
        if (extension.Equals(".tnef", StringComparison.OrdinalIgnoreCase) ||
            fileName.Equals("winmail.dat", StringComparison.OrdinalIgnoreCase)) {
            return EmailFileFormat.Tnef;
        }
        throw new NotSupportedException(
            "Cannot infer the email format from the destination filename. Use .eml, .msg, .oft, .tnef, or winmail.dat, or call Save with an explicit EmailFileFormat.");
    }
}
