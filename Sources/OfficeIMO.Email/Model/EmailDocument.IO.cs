using OfficeIMO.Core.Internal;
namespace OfficeIMO.Email;

public sealed partial class EmailDocument {
    /// <summary>Gets the file this message was loaded from or last saved to, or null.</summary>
    public string? FilePath { get; internal set; }

    /// <summary>
    /// Loads one EML, MSG, OFT, or TNEF artifact with the default bounded policy.
    /// Use <see cref="EmailDocumentReader"/> when the caller also needs structured diagnostics.
    /// </summary>
    public static EmailDocument Load(string filePath, EmailReaderOptions? options = null,
        CancellationToken cancellationToken = default) =>
        GetDocumentOrThrow(new EmailDocumentReader(options ?? EmailReaderOptions.Default)
            .ReadDocument(filePath, cancellationToken), filePath);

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
        return GetDocumentOrThrow(result, filePath);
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

    /// <summary>Saves the message back to the file it was opened from.</summary>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written and what could not be kept.</returns>
    public EmailWriteResult Save(EmailSaveOptions? options = null, CancellationToken cancellationToken = default) =>
        Save(FilePath ?? throw new InvalidOperationException("The message has no associated file. Pass a path or a stream."), options, cancellationToken);

    /// <summary>
    /// Saves the message to a file, which becomes the associated file. The extension selects the format unless
    /// <see cref="EmailSaveOptions.Format"/> names one.
    /// </summary>
    /// <param name="path">Destination path.</param>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written and what could not be kept.</returns>
    public EmailWriteResult Save(string path, EmailSaveOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(path);
        cancellationToken.ThrowIfCancellationRequested();
        EmailFileFormat format = options?.Format ?? InferOutputFormat(path);
        EmailSaveOptions effective = PrepareSave(options, out IProgress<OfficeProgress>? progress);
        OfficeFileCommit.ConflictPolicy conflict = OfficeFileCommit.ForSave(effective.FileConflict, nameof(effective.FileConflict), path);
        string stagingPath = string.Empty;
        try {
            EmailWriteResult result;
            using (FileStream staging = OfficeFileCommit.CreateTemporaryFile(
                       path, FileOptions.SequentialScan, out stagingPath)) {
                result = new EmailDocumentWriter(effective).Write(this, staging, format);
                result.ThrowIfFailed("The email artifact could not be saved");
            }
            cancellationToken.ThrowIfCancellationRequested();
            OfficeFileCommit.CommitTemporaryFile(stagingPath, path, conflict);
            stagingPath = string.Empty;
            FilePath = Path.GetFullPath(path);
            return Completed(result, progress, FilePath);
        } finally {
            DeleteStagedFile(stagingPath);
        }
    }

    /// <summary>
    /// Saves the message to a stream, which stays open, as EML unless <see cref="EmailSaveOptions.Format"/> names another format.
    /// The associated file does not change.
    /// </summary>
    /// <param name="stream">Writable destination stream.</param>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written and what could not be kept.</returns>
    public EmailWriteResult Save(Stream stream, EmailSaveOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        EmailFileFormat format = options?.Format ?? EmailFileFormat.Eml;
        ArgumentNullException.ThrowIfNull(stream);
        if (!stream.CanWrite) throw new ArgumentException("The stream must be writable.", nameof(stream));
        EmailSaveOptions effective = PrepareSave(options, out IProgress<OfficeProgress>? progress);
        using FileStream staging = OfficeTemporaryFile.Create(
            "officeimo-email-write-", ".tmp", FileOptions.SequentialScan, out _);
        EmailWriteResult result = new EmailDocumentWriter(effective).Write(this, staging, format);
        result.ThrowIfFailed("The email artifact could not be saved");
        cancellationToken.ThrowIfCancellationRequested();
        OfficeStreamWriter.Write(stream, output => CopyStagedOutput(staging, output));
        return Completed(result, progress);
    }

    /// <summary>Asynchronously saves the message back to the file it was opened from.</summary>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written and what could not be kept.</returns>
    public Task<EmailWriteResult> SaveAsync(EmailSaveOptions? options = null, CancellationToken cancellationToken = default) =>
        SaveAsync(FilePath ?? throw new InvalidOperationException("The message has no associated file. Pass a path or a stream."), options, cancellationToken);

    /// <summary>
    /// Asynchronously saves the message to a file, which becomes the associated file. The extension selects the format unless
    /// <see cref="EmailSaveOptions.Format"/> names one.
    /// </summary>
    /// <param name="path">Destination path.</param>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written and what could not be kept.</returns>
    public async Task<EmailWriteResult> SaveAsync(string path, EmailSaveOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(path);
        cancellationToken.ThrowIfCancellationRequested();
        EmailFileFormat format = options?.Format ?? InferOutputFormat(path);
        EmailSaveOptions effective = PrepareSave(options, out IProgress<OfficeProgress>? progress);
        OfficeFileCommit.ConflictPolicy conflict = OfficeFileCommit.ForSave(effective.FileConflict, nameof(effective.FileConflict), path);
        string stagingPath = string.Empty;
        try {
            EmailWriteResult result;
            using (FileStream staging = OfficeFileCommit.CreateTemporaryFile(
                       path, FileOptions.Asynchronous | FileOptions.SequentialScan, out stagingPath)) {
                result = await new EmailDocumentWriter(effective).WriteAsync(this, staging, format, cancellationToken)
                    .ConfigureAwait(false);
                result.ThrowIfFailed("The email artifact could not be saved");
            }
            cancellationToken.ThrowIfCancellationRequested();
            OfficeFileCommit.CommitTemporaryFile(stagingPath, path, conflict);
            stagingPath = string.Empty;
            FilePath = Path.GetFullPath(path);
            return Completed(result, progress, FilePath);
        } finally {
            DeleteStagedFile(stagingPath);
        }
    }

    /// <summary>
    /// Asynchronously saves the message to a stream, which stays open, as EML unless <see cref="EmailSaveOptions.Format"/> names another format.
    /// The associated file does not change.
    /// </summary>
    /// <param name="stream">Writable destination stream.</param>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written and what could not be kept.</returns>
    public async Task<EmailWriteResult> SaveAsync(Stream stream, EmailSaveOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        EmailFileFormat format = options?.Format ?? EmailFileFormat.Eml;
        ArgumentNullException.ThrowIfNull(stream);
        if (!stream.CanWrite) throw new ArgumentException("The stream must be writable.", nameof(stream));
        EmailSaveOptions effective = PrepareSave(options, out IProgress<OfficeProgress>? progress);
        using FileStream staging = OfficeTemporaryFile.Create(
            "officeimo-email-write-", ".tmp",
            FileOptions.Asynchronous | FileOptions.SequentialScan, out _);
        EmailWriteResult result = await new EmailDocumentWriter(effective).WriteAsync(this, staging, format, cancellationToken)
            .ConfigureAwait(false);
        result.ThrowIfFailed("The email artifact could not be saved");
        await OfficeStreamWriter.WriteAsync(stream,
            (output, token) => CopyStagedOutputAsync(staging, output, token), cancellationToken)
            .ConfigureAwait(false);
        return Completed(result, progress);
    }

    /// <summary>Returns the message as bytes, as EML unless <see cref="EmailSaveOptions.Format"/> names another format.</summary>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the encoding.</param>
    public byte[] ToBytes(EmailSaveOptions? options = null, CancellationToken cancellationToken = default) {
        if (options?.OnReport is { } onReport) return OfficeReportDelivery.Bytes(onReport, output => Save(output, options, cancellationToken));
        cancellationToken.ThrowIfCancellationRequested();
        EmailSaveOptions effective = EmailSaveOptions.Snapshot(options);
        byte[] data = new EmailDocumentWriter(effective).ToBytes(this, effective.Format ?? EmailFileFormat.Eml, out EmailWriteResult result);
        result.ThrowIfFailed("The email artifact could not be saved");
        return data;
    }

    /// <summary>Returns the message as a new stream positioned at the beginning.</summary>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the encoding.</param>
    public MemoryStream ToStream(EmailSaveOptions? options = null, CancellationToken cancellationToken = default) => new(ToBytes(options, cancellationToken));

    // The writer fills a staging file here, so the save reports completion itself once the destination holds the message.
    private static EmailSaveOptions PrepareSave(EmailSaveOptions? options, out IProgress<OfficeProgress>? progress) {
        EmailSaveOptions effective = EmailSaveOptions.Snapshot(options);
        progress = effective.Progress;
        effective.Progress = null;
        return effective;
    }

    private static EmailWriteResult Completed(EmailWriteResult result, IProgress<OfficeProgress>? progress, string? path = null) {
        progress?.Report(new OfficeProgress(OfficeProgressStage.Completed, 1, 1, destinationPath: path, completedBytes: result.BytesWritten));
        return result.At(path);
    }

    private static EmailDocument GetDocumentOrThrow(EmailReadResult result, string? filePath = null) {
        if (!result.HasErrors) {
            if (filePath != null) result.Document.FilePath = Path.GetFullPath(filePath);
            return result.Document;
        }
        throw CreateDiagnosticException("The email artifact could not be loaded", result.Diagnostics);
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
            "Cannot infer the email format from the destination filename. Use .eml, .msg, .oft, .tnef, or winmail.dat, or set EmailSaveOptions.Format.");
    }
}
