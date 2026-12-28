using OfficeIMO.Core.Internal;
using OfficeIMO.Email.Store;
namespace OfficeIMO.Email;

public sealed partial class EmailDocument : IOfficeDocument {
    OfficeDocumentFormat IOfficeDocument.Format => OfficeDocumentFormat.Email;

    private System.IO.Stream? _destinationStream;

    internal EmailDocument() { }

    /// <summary>Creates an empty message in memory without associating a file.</summary>
    public static EmailDocument Create(EmailCreateOptions? options = null) => new EmailDocument { ComposedAt = DateTimeOffset.Now };

    /// <summary>When a new message was created. EML output uses it while <see cref="Date"/> is not set. A message that was read has none.</summary>
    internal DateTimeOffset? ComposedAt { get; private set; }

    private IDisposable? _contentResources;

    /// <summary>Gets the file this message was loaded from or last saved to, or null.</summary>
    public string? FilePath { get; internal set; }

    /// <summary>Creates a document bound to a writable, seekable stream. Saving replaces its contents and leaves it open.</summary>
    /// <param name="stream">The destination that saving replaces.</param>
    /// <param name="options">Creation settings, or <see langword="null"/> for the defaults.</param>
    public static EmailDocument Create(System.IO.Stream stream, EmailCreateOptions? options = null) {
        global::OfficeIMO.Core.Internal.OfficeDocumentLifecycle.EnsureAssociatedDestination(stream, nameof(stream));
        var document = Create(options);
        document._destinationStream = stream;
        return document;
    }

    /// <summary>Creates an empty message associated with a file. The file is written on save.</summary>
    /// <param name="path">The file that saving writes.</param>
    /// <param name="options">Creation settings, or <see langword="null"/> for the defaults.</param>
    public static EmailDocument Create(string path, EmailCreateOptions? options = null) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        EmailDocument document = Create(options);
        document.FilePath = Path.GetFullPath(path);
        return document;
    }

    /// <summary>
    /// Deletes the temporary files that hold attachment content when the message was loaded with
    /// <see cref="EmailReadContentStorage.TemporaryFiles"/>; their attachment content can no longer be opened afterwards.
    /// </summary>
    public void Dispose() {
        IDisposable? resources = _contentResources;
        _contentResources = null;
        resources?.Dispose();
    }

    /// <summary>
    /// Loads one EML, EMLX, MSG, OFT or TNEF artifact. An Apple Mail <c>.emlx</c> file must hold exactly one message.
    /// </summary>
    /// <param name="path">Source file.</param>
    /// <param name="options">Limits, content storage and the report callback, or null for the bounded defaults.</param>
    /// <param name="cancellationToken">Cancels the load.</param>
    public static EmailDocument Load(string path, EmailLoadOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(path);
        EmailLoadOptions effective = Effective(options);
        return OfficeInvalidFile.Read(OfficeLimitOwners.Email, () => IsEmlx(path)
            ? LoadEmlx(storeOptions => EmailStore.ReadAll(path, storeOptions, cancellationToken), effective, path)
            : Complete(effective.ContentStorage == EmailReadContentStorage.Memory
                ? new EmailDocumentReader(effective).ReadDocument(path, cancellationToken)
                : new EmailDocumentReader(effective).ReadDocument(path, effective.ContentStorage, cancellationToken), effective, path));
    }

    /// <summary>
    /// Loads one artifact from memory. Set <see cref="EmailLoadOptions.SourceName"/> when the bytes are an Outlook template
    /// (<c>.oft</c>) or an Apple Mail message (<c>.emlx</c>).
    /// </summary>
    /// <param name="bytes">Source bytes.</param>
    /// <param name="options">Limits, content storage and the report callback, or null for the bounded defaults.</param>
    /// <param name="cancellationToken">Cancels the load.</param>
    public static EmailDocument Load(ReadOnlyMemory<byte> bytes, EmailLoadOptions? options = null,
        CancellationToken cancellationToken = default) {
        EmailLoadOptions effective = Effective(options);
        byte[] data = EmailBytes.AsArray(bytes);
        if (IsEmlx(effective.SourceName) || effective.ContentStorage != EmailReadContentStorage.Memory) {
            using var stream = new MemoryStream(data, writable: false);
            return Load(stream, effective, cancellationToken);
        }
        return OfficeInvalidFile.Read(OfficeLimitOwners.Email, () => Complete(
            new EmailDocumentReader(effective).ReadDocument(data, effective.SourceName, cancellationToken), effective, null));
    }

    /// <summary>
    /// Loads one artifact without closing the stream. Seekable streams are read from the beginning and restored to their
    /// original position; non-seekable streams are read forward from their current position. Set
    /// <see cref="EmailLoadOptions.SourceName"/> when the stream holds an Outlook template or an Apple Mail message.
    /// </summary>
    /// <param name="stream">Readable source stream.</param>
    /// <param name="options">Limits, content storage and the report callback, or null for the bounded defaults.</param>
    /// <param name="cancellationToken">Cancels the load.</param>
    public static EmailDocument Load(Stream stream, EmailLoadOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(stream);
        EmailLoadOptions effective = Effective(options);
        return OfficeInvalidFile.Read(OfficeLimitOwners.Email, () => IsEmlx(effective.SourceName)
            ? LoadEmlx(storeOptions => ReadEmlxStream(storeOptions, stream, effective, cancellationToken), effective, null)
            : Complete(new EmailDocumentReader(effective).ReadDocument(stream, effective.ContentStorage, effective.SourceName,
                cancellationToken), effective, null));
    }

    /// <summary>Asynchronously loads one EML, EMLX, MSG, OFT or TNEF artifact.</summary>
    /// <param name="path">Source file.</param>
    /// <param name="options">Limits, content storage and the report callback, or null for the bounded defaults.</param>
    /// <param name="cancellationToken">Cancels the load.</param>
    public static Task<EmailDocument> LoadAsync(string path, EmailLoadOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(path);
        EmailLoadOptions effective = Effective(options);
        if (IsEmlx(path)) return System.Threading.Tasks.Task.Run(() => Load(path, effective, cancellationToken), cancellationToken);
        return OfficeInvalidFile.ReadAsync(OfficeLimitOwners.Email, async () => Complete(
            await new EmailDocumentReader(effective).ReadDocumentAsync(path, effective.ContentStorage, cancellationToken)
                .ConfigureAwait(false), effective, path));
    }

    /// <summary>
    /// Asynchronously loads one artifact without closing the stream. Seekable streams are read from the beginning
    /// and restored to their original position; non-seekable streams are read forward.
    /// </summary>
    /// <param name="stream">Readable source stream.</param>
    /// <param name="options">Limits, content storage and the report callback, or null for the bounded defaults.</param>
    /// <param name="cancellationToken">Cancels the load.</param>
    public static Task<EmailDocument> LoadAsync(Stream stream, EmailLoadOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(stream);
        EmailLoadOptions effective = Effective(options);
        if (IsEmlx(effective.SourceName)) return System.Threading.Tasks.Task.Run(() => Load(stream, effective, cancellationToken), cancellationToken);
        return OfficeInvalidFile.ReadAsync(OfficeLimitOwners.Email, async () => Complete(
            await new EmailDocumentReader(effective).ReadDocumentAsync(stream, effective.ContentStorage, effective.SourceName,
                cancellationToken).ConfigureAwait(false), effective, null));
    }

    /// <summary>Detects the artifact format from content rather than the file name.</summary>
    /// <param name="bytes">Artifact bytes.</param>
    public static EmailFileFormat DetectFormat(ReadOnlyMemory<byte> bytes) =>
        EmailDocumentReader.DetectFormat(EmailBytes.AsArray(bytes));

    /// <summary>
    /// Detects the artifact format from the beginning of a seekable stream and restores its position.
    /// Non-seekable streams are inspected forward from their current position.
    /// </summary>
    /// <param name="stream">Readable source stream.</param>
    /// <param name="options">Input limits, or null for the bounded defaults.</param>
    public static EmailFileFormat DetectFormat(Stream stream, EmailLoadOptions? options = null) =>
        EmailDocumentReader.DetectFormat(stream, options);

    private static EmailLoadOptions Effective(EmailLoadOptions? options) => (options ?? new EmailLoadOptions()).Validated();

    private static bool IsEmlx(string? name) =>
        name != null && string.Equals(Path.GetExtension(name), ".emlx", StringComparison.OrdinalIgnoreCase);

    // Hands the read to the caller's report, then either throws for a failed read or returns the document, which takes over
    // the temporary content files of a file-backed read.
    private static EmailDocument Complete(EmailReadResult result, EmailLoadOptions options, string? filePath) {
        try {
            options.OnReport?.Invoke(new EmailLoadReport(result));
            EmailDocument document = GetDocumentOrThrow(result, filePath);
            ApplyMailboxState(document);
            document._contentResources = result.DetachResources();
            return document;
        } finally {
            result.Dispose();
        }
    }

    /// <summary>Returns the message of a finished read, associated with its file and owning the read's temporary content files.</summary>
    internal static EmailDocument TakeOver(EmailReadResult result, string filePath) {
        EmailDocument document = result.Document;
        ApplyMailboxState(document);
        document.FilePath = Path.GetFullPath(filePath);
        document._contentResources = result.DetachResources();
        return document;
    }

    // A message file has no other place for these flags. A mailbox that keeps them elsewhere reads its messages itself.
    private static void ApplyMailboxState(EmailDocument document) {
        if (document.Format == EmailFileFormat.Eml) MboxStatusFlags.ApplyFromHeaders(document);
    }

    private static EmailStoreReadResult ReadEmlxStream(EmailStoreReaderOptions storeOptions, Stream stream, EmailLoadOptions options,
        CancellationToken cancellationToken) {
        if (stream.CanSeek) return EmailStore.ReadAll(stream, options.SourceName, storeOptions, cancellationToken);
        using var buffered = new MemoryStream(EmailByteReader.ReadAll(stream, options.MaxInputBytes, cancellationToken), writable: false);
        return EmailStore.ReadAll(buffered, options.SourceName, storeOptions, cancellationToken);
    }

    // An EMLX file is one Apple Mail message in a store envelope, so it is read through the store reader and must hold
    // exactly one message.
    private static EmailDocument LoadEmlx(Func<EmailStoreReaderOptions, EmailStoreReadResult> read, EmailLoadOptions options, string? filePath) {
        EmailLoadOptions messageOptions = options.Clone();
        messageOptions.SourceName = null;
        messageOptions.OnReport = null;
        var storeOptions = new EmailStoreReaderOptions {
            EmlxMessageOptions = messageOptions,
            MaxInputBytes = options.MaxInputBytes,
            MaxItems = 1,
            MaxPropertiesPerItem = options.MaxMapiProperties,
            MaxDecodedPropertyBytes = options.MaxDecodedPropertyBytes,
            MaxAttachments = options.MaxAttachments,
            MaxAttachmentBytes = options.MaxAttachmentBytes,
            MaxTotalAttachmentBytes = options.MaxTotalAttachmentBytes,
            RetainAttachmentContent = options.IncludeAttachmentContent,
            MaxNestedMessageDepth = options.MaxNestedMessageDepth,
            MaxMessageBytes = options.MaxInputBytes
        };
        if (options.ContentStorage == EmailReadContentStorage.TemporaryFiles && options.IncludeAttachmentContent) {
            storeOptions.EmlxDocumentResources = new EmailStoreReadResources(storeOptions);
        }
        try {
            EmailStoreReadResult result = read(storeOptions);
            return CompleteEmlx(result, options, filePath, storeOptions.EmlxDocumentResources);
        } catch {
            storeOptions.EmlxDocumentResources?.Dispose();
            throw;
        }
    }

    private const string EmlxMessageCountDiagnosticCode = "EMAIL_EMLX_MESSAGE_COUNT";

    private static EmailDocument CompleteEmlx(EmailStoreReadResult result, EmailLoadOptions options, string? filePath,
        EmailStoreReadResources? resources) {
        EmailDocument[] documents = result.Store.Folders.SelectMany(static folder => folder.Items).Select(static item => item.Document).ToArray();
        var diagnostics = new List<EmailDiagnostic>(result.Diagnostics.Select(static diagnostic => diagnostic.AsMessageFinding()));
        if (documents.Length != 1) {
            diagnostics.Add(new EmailDiagnostic(EmlxMessageCountDiagnosticCode,
                $"The EMLX artifact contained {documents.Length} messages; exactly one was expected.", OfficeDiagnosticSeverity.Error));
        }
        EmailDocument document = documents.Length == 1
            ? documents[0]
            : new EmailDocument { OutlookItemKind = OutlookItemKind.Unknown };
        // An entry without a readable message keeps its unknown format, so the load is refused.
        if (HoldsMessage(document)) document.Format = EmailFileFormat.Emlx;
        if (document.RawSource != null) {
            document.RawSourceModelFingerprint = EmailDocumentStateFingerprint.TryCompute(document);
            diagnostics.RemoveAll(static diagnostic => diagnostic.Code == "EMAIL_STREAMING_RAW_SOURCE_NOT_RETAINED");
        }
        // The envelope added its flags and dates after the message was parsed. That is not an edit of the calendar or contact.
        if (document.MimeSemanticSourceModelFingerprint is { Length: > 0 }) {
            document.MimeSemanticSourceModelFingerprint = EmailDocumentStateFingerprint.TryCompute(document);
        }
        return Complete(new EmailReadResult(document, diagnostics.AsReadOnly(), result.BytesRead, resources), options, filePath);
    }

    /// <summary>Saves the message back to the file it was opened from.</summary>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written and what could not be kept.</returns>
    public EmailSaveReport Save(EmailSaveOptions? options = null, CancellationToken cancellationToken = default) =>
        _destinationStream is { } stream
            ? Save(stream, options, cancellationToken)
            : Save(FilePath ?? throw new InvalidOperationException("The message has no associated file. Pass a path or a stream."), options, cancellationToken);

    /// <summary>
    /// Saves the message to a file, which becomes the associated file. The extension selects the format unless
    /// <see cref="EmailSaveOptions.Format"/> names one.
    /// </summary>
    /// <param name="path">Destination path.</param>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written and what could not be kept.</returns>
    public EmailSaveReport Save(string path, EmailSaveOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(path);
        if (options?.Format != null) OfficeIMO.Core.Internal.OfficeDestinationFormat.RequireExtension(path, "email", new[] { ".eml", ".mime", ".msg", ".oft", ".tnef", ".emlx", ".mht", ".mhtml" }, FilePath);
        cancellationToken.ThrowIfCancellationRequested();
        EmailFileFormat format = options?.Format ?? InferOutputFormat(path);
        EmailSaveOptions effective = PrepareSave(options, out IProgress<OfficeProgress>? progress);
        OfficeFileCommit.ConflictPolicy conflict = OfficeFileCommit.ForSave(effective.FileConflict, nameof(effective.FileConflict), path);
        string stagingPath = string.Empty;
        try {
            EmailSaveReport result;
            using (FileStream staging = OfficeFileCommit.CreateTemporaryFile(
                       path, FileOptions.SequentialScan, out stagingPath)) {
                result = Write(effective, staging, format);
                result.ThrowIfFailed("The email artifact could not be saved");
            }
            cancellationToken.ThrowIfCancellationRequested();
            OfficeFileCommit.CommitTemporaryFile(stagingPath, path, conflict);
            stagingPath = string.Empty;
            FilePath = Path.GetFullPath(path);
            _destinationStream = null;
            return Completed(result, progress, FilePath);
        } finally {
            DeleteStagedFile(stagingPath);
        }
    }

    /// <summary>
    /// Saves the message to a stream, which stays open, as EML unless <see cref="EmailSaveOptions.Format"/> names another format.
    /// This also applies to a message loaded from another format: pass <see cref="Format"/> to keep the format it was loaded from.
    /// The associated file does not change.
    /// </summary>
    /// <param name="stream">Writable destination stream.</param>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written and what could not be kept.</returns>
    public EmailSaveReport Save(Stream stream, EmailSaveOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        EmailFileFormat format = options?.Format ?? EmailFileFormat.Eml;
        ArgumentNullException.ThrowIfNull(stream);
        if (!stream.CanWrite) throw new ArgumentException("The stream must be writable.", nameof(stream));
        EmailSaveOptions effective = PrepareSave(options, out IProgress<OfficeProgress>? progress);
        using var staging = new EmailSaveBuffer();
        EmailSaveReport result = Write(effective, staging, format);
        result.ThrowIfFailed("The email artifact could not be saved");
        staging.Position = 0;
        OfficeStreamWriter.WriteAll(stream, staging, cancellationToken);
        return Completed(result, progress);
    }

    /// <summary>Asynchronously saves the message back to the file it was opened from.</summary>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written and what could not be kept.</returns>
    public Task<EmailSaveReport> SaveAsync(EmailSaveOptions? options = null, CancellationToken cancellationToken = default) =>
        _destinationStream is { } stream
            ? SaveAsync(stream, options, cancellationToken)
            : SaveAsync(FilePath ?? throw new InvalidOperationException("The message has no associated file. Pass a path or a stream."), options, cancellationToken);

    /// <summary>
    /// Asynchronously saves the message to a file, which becomes the associated file. The extension selects the format unless
    /// <see cref="EmailSaveOptions.Format"/> names one.
    /// </summary>
    /// <param name="path">Destination path.</param>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written and what could not be kept.</returns>
    public async Task<EmailSaveReport> SaveAsync(string path, EmailSaveOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(path);
        if (options?.Format != null) OfficeIMO.Core.Internal.OfficeDestinationFormat.RequireExtension(path, "email", new[] { ".eml", ".mime", ".msg", ".oft", ".tnef", ".emlx", ".mht", ".mhtml" }, FilePath);
        cancellationToken.ThrowIfCancellationRequested();
        EmailFileFormat format = options?.Format ?? InferOutputFormat(path);
        EmailSaveOptions effective = PrepareSave(options, out IProgress<OfficeProgress>? progress);
        OfficeFileCommit.ConflictPolicy conflict = OfficeFileCommit.ForSave(effective.FileConflict, nameof(effective.FileConflict), path);
        string stagingPath = string.Empty;
        try {
            EmailSaveReport result;
            using (FileStream staging = OfficeFileCommit.CreateTemporaryFile(
                       path, FileOptions.Asynchronous | FileOptions.SequentialScan, out stagingPath)) {
                result = await WriteAsync(effective, staging, format, cancellationToken).ConfigureAwait(false);
                result.ThrowIfFailed("The email artifact could not be saved");
            }
            cancellationToken.ThrowIfCancellationRequested();
            OfficeFileCommit.CommitTemporaryFile(stagingPath, path, conflict);
            stagingPath = string.Empty;
            FilePath = Path.GetFullPath(path);
            _destinationStream = null;
            return Completed(result, progress, FilePath);
        } finally {
            DeleteStagedFile(stagingPath);
        }
    }

    /// <summary>
    /// Asynchronously saves the message to a stream, which stays open, as EML unless <see cref="EmailSaveOptions.Format"/> names another format.
    /// This also applies to a message loaded from another format: pass <see cref="Format"/> to keep the format it was loaded from.
    /// The associated file does not change.
    /// </summary>
    /// <param name="stream">Writable destination stream.</param>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written and what could not be kept.</returns>
    public async Task<EmailSaveReport> SaveAsync(Stream stream, EmailSaveOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        EmailFileFormat format = options?.Format ?? EmailFileFormat.Eml;
        ArgumentNullException.ThrowIfNull(stream);
        if (!stream.CanWrite) throw new ArgumentException("The stream must be writable.", nameof(stream));
        EmailSaveOptions effective = PrepareSave(options, out IProgress<OfficeProgress>? progress);
        using var staging = new EmailSaveBuffer(isAsync: true);
        EmailSaveReport result = await WriteAsync(effective, staging, format, cancellationToken).ConfigureAwait(false);
        result.ThrowIfFailed("The email artifact could not be saved");
        staging.Position = 0;
        await OfficeStreamWriter.WriteAllAsync(stream, staging, cancellationToken).ConfigureAwait(false);
        return Completed(result, progress);
    }

    /// <summary>
    /// Returns the message as bytes, as EML unless <see cref="EmailSaveOptions.Format"/> names another format. This also applies to a
    /// message loaded from another format: pass <see cref="Format"/> to keep the format it was loaded from.
    /// </summary>
    /// <remarks>
    /// The result has no place for warnings, for example about a DKIM signature that was removed. They come through
    /// <see cref="OfficeOutputOptions.OnReport"/>, or in the result of <see cref="Save(Stream, EmailSaveOptions, CancellationToken)"/>.
    /// </remarks>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the encoding.</param>
    public byte[] ToBytes(EmailSaveOptions? options = null, CancellationToken cancellationToken = default) {
        if (options?.OnReport is { } onReport) return OfficeReportDelivery.Bytes(onReport, output => Save(output, options, cancellationToken));
        cancellationToken.ThrowIfCancellationRequested();
        EmailSaveOptions effective = EmailSaveOptions.Snapshot(options);
        if (effective.Format == EmailFileFormat.Emlx) {
            using var output = new MemoryStream();
            Save(output, effective, cancellationToken);
            return output.ToArray();
        }
        byte[] data = new EmailDocumentWriter(effective).ToBytes(this, effective.Format ?? EmailFileFormat.Eml, out EmailSaveReport result);
        result.ThrowIfFailed("The email artifact could not be saved");
        return data;
    }

    /// <summary>
    /// Reports what a save would lose or change, without writing anything. The target is <see cref="EmailSaveOptions.Format"/>,
    /// or EML when it is not set.
    /// </summary>
    /// <param name="options">The save settings to check, or null for the defaults.</param>
    public EmailConversionReport AnalyzeConversion(EmailSaveOptions? options = null) {
        EmailSaveOptions effective = EmailSaveOptions.Snapshot(options);
        return new EmailDocumentWriter(effective).AnalyzeConversion(this, effective.Format ?? EmailFileFormat.Eml);
    }

    /// <summary>
    /// Saves the attachments to a directory with portable names, without overwriting existing files, opening linked paths or
    /// changing the message. Keep the directory under your control while this runs. The result lists source names and paths;
    /// treat it as mail data. Files completed before a cancellation or a later failure stay.
    /// </summary>
    /// <param name="directory">Destination directory, created when missing.</param>
    /// <param name="options">Which attachments to save and the limits, or null for every visible attachment.</param>
    /// <param name="cancellationToken">Cancels the extraction between files.</param>
    public EmailAttachmentExtractionResult ExtractAttachments(string directory, EmailAttachmentExtractionOptions? options = null,
        CancellationToken cancellationToken = default) =>
        EmailAttachmentExtractor.Extract(this, directory, options, cancellationToken);

    /// <summary>Asynchronously saves the attachments to a directory, like <see cref="ExtractAttachments"/>.</summary>
    /// <param name="directory">Destination directory, created when missing.</param>
    /// <param name="options">Which attachments to save and the limits, or null for every visible attachment.</param>
    /// <param name="cancellationToken">Cancels the extraction between files.</param>
    public Task<EmailAttachmentExtractionResult> ExtractAttachmentsAsync(string directory,
        EmailAttachmentExtractionOptions? options = null, CancellationToken cancellationToken = default) =>
        EmailAttachmentExtractor.ExtractAsync(this, directory, options, cancellationToken);

    private EmailSaveReport Write(EmailSaveOptions options, Stream staging, EmailFileFormat format) =>
        format == EmailFileFormat.Emlx
            ? new EmailStoreEmlxWriter(EmailStoreEmlxWriterOptions.From(options)).Write(this, staging)
            : new EmailDocumentWriter(options).Write(this, staging, format);

    private Task<EmailSaveReport> WriteAsync(EmailSaveOptions options, Stream staging, EmailFileFormat format,
        CancellationToken cancellationToken) =>
        format == EmailFileFormat.Emlx
            ? new EmailStoreEmlxWriter(EmailStoreEmlxWriterOptions.From(options)).WriteAsync(this, staging, cancellationToken)
            : new EmailDocumentWriter(options).WriteAsync(this, staging, format, cancellationToken);

    // The writer fills a staging file here, so the save reports completion itself once the destination holds the message.
    private static EmailSaveOptions PrepareSave(EmailSaveOptions? options, out IProgress<OfficeProgress>? progress) {
        EmailSaveOptions effective = EmailSaveOptions.Snapshot(options);
        progress = effective.Progress;
        effective.Progress = null;
        return effective;
    }

    private static EmailSaveReport Completed(EmailSaveReport result, IProgress<OfficeProgress>? progress, string? path = null) {
        progress?.Report(new OfficeProgress(OfficeProgressStage.Completed, 1, 1, destinationPath: path, completedBytes: result.BytesWritten));
        return result.At(path);
    }

    private static EmailDocument GetDocumentOrThrow(EmailReadResult result, string? filePath = null) {
        if (!result.HasErrors || HoldsMessage(result)) {
            if (filePath != null) result.Document.FilePath = Path.GetFullPath(filePath);
            return result.Document;
        }
        throw CreateDiagnosticException("The email artifact could not be loaded", result.Diagnostics);
    }

    // A damaged part is reported and the rest of the message stays usable. Only an artifact without a message is refused.
    private static bool HoldsMessage(EmailReadResult result) {
        // A diagnostic with a limit name means that reading stopped early to protect the host.
        if (result.Diagnostics.Any(static diagnostic => diagnostic.Severity == OfficeDiagnosticSeverity.Error &&
                (diagnostic.LimitName != null || diagnostic.Code == EmlxMessageCountDiagnosticCode))) return false;
        return HoldsMessage(result.Document);
    }

    internal static bool HoldsMessage(EmailDocument document) {
        switch (document.Format) {
            case EmailFileFormat.Unknown:
            case EmailFileFormat.Mbox:
                return false;
            case EmailFileFormat.OutlookMsg:
            case EmailFileFormat.OutlookTemplate:
                return document.MapiProperties.Count > 0 || document.Attachments.Count > 0;
            case EmailFileFormat.Tnef:
                return document.TnefAttributes.Count > 0 || document.MapiProperties.Count > 0 || document.Attachments.Count > 0;
            default:
                return true;
        }
    }

    private static InvalidDataException CreateDiagnosticException(string message,
        IReadOnlyList<EmailDiagnostic> diagnostics) {
        foreach (EmailDiagnostic diagnostic in diagnostics) {
            if (diagnostic.Severity == OfficeDiagnosticSeverity.Error) {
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
        if (extension.Equals(".emlx", StringComparison.OrdinalIgnoreCase)) return EmailFileFormat.Emlx;
        if (extension.Equals(".tnef", StringComparison.OrdinalIgnoreCase) ||
            fileName.Equals("winmail.dat", StringComparison.OrdinalIgnoreCase)) {
            return EmailFileFormat.Tnef;
        }
        throw new NotSupportedException(
            "Cannot infer the email format from the destination filename. Use .eml, .msg, .oft, .tnef, .emlx, or winmail.dat, or set EmailSaveOptions.Format.");
    }
}
