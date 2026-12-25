using OfficeIMO.Core.Internal;

namespace OfficeIMO.Email;

/// <summary>Supported Unix mailbox conventions for escaping body lines and finding the end of a message.</summary>
public enum MboxVariant {
    /// <summary>
    /// Detect the convention of each message while reading. A Content-Length that ends exactly at the next separator frames the
    /// message; a line inside it that looks like a dated separator still starts a new message, so no message is hidden.
    /// </summary>
    Auto = 0,
    /// <summary>Escape only body lines that begin with "From ".</summary>
    Mboxo = 1,
    /// <summary>Escape every body line matching one or more angle brackets followed by "From ".</summary>
    Mboxrd = 2,
    /// <summary>Escape like <see cref="Mboxo"/> and give each message's stored body size in a Content-Length header.</summary>
    Mboxcl = 3,
    /// <summary>Leave body lines unescaped; only the Content-Length header tells where each message ends.</summary>
    Mboxcl2 = 4
}

/// <summary>One message and its mbox envelope metadata.</summary>
public sealed class EmailMailboxEntry {
    /// <summary>Creates a mailbox entry.</summary>
    public EmailMailboxEntry(EmailDocument document) {
        Document = document ?? throw new ArgumentNullException(nameof(document));
    }

    /// <summary>Parsed email document.</summary>
    public EmailDocument Document { get; }
    /// <summary>Envelope sender from the separator line.</summary>
    public string? EnvelopeSender { get; set; }
    /// <summary>Envelope timestamp when parseable.</summary>
    public DateTimeOffset? EnvelopeDate { get; set; }
    /// <summary>Original separator line without its line ending; a safe ASCII value is preserved on write.</summary>
    public string? RawFromLine { get; set; }
}

/// <summary>Ordered Unix mailbox aggregate.</summary>
public sealed class EmailMailbox : IDisposable {
    private System.IO.Stream? _destinationStream;

    internal EmailMailbox() { }

    /// <summary>Creates an empty mailbox in memory without associating a file.</summary>
    public static EmailMailbox Create(EmailMailboxCreateOptions? options = null) => new EmailMailbox();

    private readonly List<EmailMailboxEntry> _messages = new List<EmailMailboxEntry>();

    /// <summary>Ordered mailbox messages. Use <see cref="AddMessage"/> and <see cref="RemoveMessage"/> to change them.</summary>
    public IReadOnlyList<EmailMailboxEntry> Messages => _messages;

    /// <summary>Gets the file this mailbox was loaded from or last saved to, or null.</summary>
    public string? FilePath { get; internal set; }

    /// <summary>Creates a document bound to a writable, seekable stream. Saving replaces its contents and leaves it open.</summary>
    /// <param name="stream">The destination that saving replaces.</param>
    /// <param name="options">Creation settings, or <see langword="null"/> for the defaults.</param>
    public static EmailMailbox Create(System.IO.Stream stream, EmailMailboxCreateOptions? options = null) {
        global::OfficeIMO.Core.Internal.OfficeDocumentLifecycle.EnsureAssociatedDestination(stream, nameof(stream));
        var document = Create(options);
        document._destinationStream = stream;
        return document;
    }

    /// <summary>Creates an empty mailbox associated with a file. The file is written on save.</summary>
    /// <param name="path">The file that saving writes.</param>
    /// <param name="options">Creation settings, or <see langword="null"/> for the defaults.</param>
    public static EmailMailbox Create(string path, EmailMailboxCreateOptions? options = null) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        return new EmailMailbox { FilePath = Path.GetFullPath(path) };
    }

    /// <summary>Appends a message to the mailbox.</summary>
    /// <param name="entry">The message with its envelope sender and date.</param>
    /// <returns>The added entry.</returns>
    public EmailMailboxEntry AddMessage(EmailMailboxEntry entry) {
        ArgumentNullException.ThrowIfNull(entry);
        _messages.Add(entry);
        return entry;
    }

    /// <summary>Removes a message from the mailbox.</summary>
    /// <param name="entry">The entry to remove.</param>
    /// <returns>True when the entry was part of the mailbox.</returns>
    public bool RemoveMessage(EmailMailboxEntry entry) {
        ArgumentNullException.ThrowIfNull(entry);
        return _messages.Remove(entry);
    }

    /// <summary>Releases the mailbox. A loaded mailbox holds no files open, so nothing else is released.</summary>
    public void Dispose() { }

    /// <summary>Loads an mbox mailbox from a file.</summary>
    /// <param name="path">Source file.</param>
    /// <param name="options">Limits and the report callback, or null for the bounded defaults.</param>
    /// <param name="cancellationToken">Cancels the load.</param>
    public static EmailMailbox Load(string path, EmailMailboxLoadOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(path);
        return OfficeInvalidFile.Read(OfficeLimitOwners.Email, () => RequireMailbox(Reader(options).Read(path, cancellationToken), options, path));
    }

    /// <summary>Loads an mbox mailbox from memory.</summary>
    /// <param name="bytes">Mailbox bytes.</param>
    /// <param name="options">Limits and the report callback, or null for the bounded defaults.</param>
    /// <param name="cancellationToken">Cancels the load.</param>
    public static EmailMailbox Load(ReadOnlyMemory<byte> bytes, EmailMailboxLoadOptions? options = null, CancellationToken cancellationToken = default) {
        byte[] data = EmailBytes.AsArray(bytes);
        return OfficeInvalidFile.Read(OfficeLimitOwners.Email, () => RequireMailbox(Reader(options).Read(data, cancellationToken), options));
    }

    /// <summary>Loads from the beginning of a seekable caller-owned stream and restores its position; non-seekable streams are read forward.</summary>
    /// <param name="stream">Readable source stream, which stays open.</param>
    /// <param name="options">Limits and the report callback, or null for the bounded defaults.</param>
    /// <param name="cancellationToken">Cancels the load.</param>
    public static EmailMailbox Load(Stream stream, EmailMailboxLoadOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(stream);
        return OfficeInvalidFile.Read(OfficeLimitOwners.Email, () => RequireMailbox(Reader(options).Read(stream, cancellationToken), options));
    }

    /// <summary>Asynchronously loads an mbox mailbox from a file.</summary>
    /// <param name="path">Source file.</param>
    /// <param name="options">Limits and the report callback, or null for the bounded defaults.</param>
    /// <param name="cancellationToken">Cancels the load.</param>
    public static Task<EmailMailbox> LoadAsync(string path, EmailMailboxLoadOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(path);
        EmailMailboxReader reader = Reader(options);
        return OfficeInvalidFile.ReadAsync(OfficeLimitOwners.Email, () => LoadCoreAsync(reader.ReadAsync(path, cancellationToken), options, path));
    }

    /// <summary>Asynchronously loads from the beginning of a seekable caller-owned stream and restores its position; non-seekable streams are read forward.</summary>
    /// <param name="stream">Readable source stream, which stays open.</param>
    /// <param name="options">Limits and the report callback, or null for the bounded defaults.</param>
    /// <param name="cancellationToken">Cancels the load.</param>
    public static Task<EmailMailbox> LoadAsync(Stream stream, EmailMailboxLoadOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(stream);
        EmailMailboxReader reader = Reader(options);
        return OfficeInvalidFile.ReadAsync(OfficeLimitOwners.Email, () => LoadCoreAsync(reader.ReadAsync(stream, cancellationToken), options, null));
    }

    private static async Task<EmailMailbox> LoadCoreAsync(Task<EmailMailboxReadResult> reading, EmailMailboxLoadOptions? options, string? path) =>
        RequireMailbox(await reading.ConfigureAwait(false), options, path);

    private static EmailMailboxReader Reader(EmailMailboxLoadOptions? options) => new EmailMailboxReader(options ?? new EmailMailboxLoadOptions());

    /// <summary>
    /// Reads the messages of an mbox file one at a time, for a mailbox that is too large to load as a whole. The file stays open
    /// while the sequence is enumerated.
    /// </summary>
    /// <param name="path">Source mbox file.</param>
    /// <param name="options">Limits, or null for the bounded defaults.</param>
    /// <param name="cancellationToken">Cancels the enumeration.</param>
    /// <returns>Each message with its envelope and what could not be read of it.</returns>
    public static IEnumerable<EmailMailboxEntryReadResult> ReadMessages(string path, EmailMailboxLoadOptions? options = null,
        CancellationToken cancellationToken = default) => Reader(options).ReadEntries(path, cancellationToken);

    /// <summary>
    /// Reads the messages of an mbox stream one at a time. The stream stays open, and one that can seek returns to its original
    /// position when the enumeration ends.
    /// </summary>
    /// <param name="stream">Readable source stream.</param>
    /// <param name="options">Limits, or null for the bounded defaults.</param>
    /// <param name="cancellationToken">Cancels the enumeration.</param>
    /// <returns>Each message with its envelope and what could not be read of it.</returns>
    public static IEnumerable<EmailMailboxEntryReadResult> ReadMessages(Stream stream, EmailMailboxLoadOptions? options = null,
        CancellationToken cancellationToken = default) => Reader(options).ReadEntries(stream, cancellationToken);

    /// <summary>Writes messages to an mbox file one at a time. The file is replaced only after all of them are written.</summary>
    /// <param name="messages">Messages to write, which are enumerated once.</param>
    /// <param name="path">Destination path.</param>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the write before the destination changes.</param>
    /// <returns>What was written and what could not be kept.</returns>
    public static EmailSaveReport WriteMessages(IEnumerable<EmailMailboxEntry> messages, string path,
        EmailMailboxSaveOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(messages);
        ArgumentNullException.ThrowIfNull(path);
        OfficeIMO.Core.Internal.OfficeDestinationFormat.RequireExtension(path, "mailbox", new[] { ".mbox", ".mbx" }, null);
        EmailMailboxSaveOptions effective = EmailMailboxSaveOptions.Snapshot(options);
        OfficeFileCommit.ConflictPolicy conflict = OfficeFileCommit.ForSave(effective.FileConflict, nameof(effective.FileConflict), path);
        string stagingPath = string.Empty;
        try {
            EmailSaveReport result;
            using (FileStream staging = OfficeFileCommit.CreateTemporaryFile(path, FileOptions.SequentialScan, out stagingPath)) {
                result = new EmailMailboxWriter(effective).WriteEntries(messages, staging, cancellationToken);
                result.ThrowIfFailed("The mailbox could not be written");
            }
            cancellationToken.ThrowIfCancellationRequested();
            OfficeFileCommit.CommitTemporaryFile(stagingPath, path, conflict);
            stagingPath = string.Empty;
            return result.At(Path.GetFullPath(path));
        } finally {
            if (stagingPath.Length > 0) File.Delete(stagingPath);
        }
    }

    /// <summary>
    /// Writes messages to an mbox stream one at a time, which stays open. A stream that can seek holds only these messages
    /// afterwards and keeps its old content when a limit, a refused loss or an error stops the write. A stream that cannot seek
    /// keeps the messages already written.
    /// </summary>
    /// <param name="messages">Messages to write, which are enumerated once.</param>
    /// <param name="stream">Writable destination stream.</param>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the write.</param>
    /// <returns>What was written and what could not be kept.</returns>
    public static EmailSaveReport WriteMessages(IEnumerable<EmailMailboxEntry> messages, Stream stream,
        EmailMailboxSaveOptions? options = null, CancellationToken cancellationToken = default) {
        EmailSaveReport result = new EmailMailboxWriter(EmailMailboxSaveOptions.Snapshot(options)).WriteEntries(messages, stream, cancellationToken);
        result.ThrowIfFailed("The mailbox could not be written");
        return result;
    }

    /// <summary>Saves the mailbox back to the file it was opened from.</summary>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written and what could not be kept.</returns>
    public EmailSaveReport Save(EmailMailboxSaveOptions? options = null, CancellationToken cancellationToken = default) =>
        _destinationStream is { } stream
            ? Save(stream, options, cancellationToken)
            : Save(FilePath ?? throw new InvalidOperationException("The mailbox has no associated file. Pass a path or a stream."), options, cancellationToken);

    /// <summary>Saves the mailbox to a file, which becomes the associated file.</summary>
    /// <param name="path">Destination path.</param>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written and what could not be kept.</returns>
    public EmailSaveReport Save(string path, EmailMailboxSaveOptions? options = null, CancellationToken cancellationToken = default) {
        OfficeIMO.Core.Internal.OfficeDestinationFormat.RequireExtension(path, "mailbox", new[] { ".mbox", ".mbx" }, FilePath);
        ArgumentNullException.ThrowIfNull(path);
        EmailMailboxSaveOptions effective = EmailMailboxSaveOptions.Snapshot(options);
        OfficeFileCommit.ConflictPolicy conflict = OfficeFileCommit.ForSave(effective.FileConflict, nameof(effective.FileConflict), path);
        byte[] bytes = Encode(effective, cancellationToken, out EmailMailboxWriter writer, out EmailSaveReport result);
        OfficeFileCommit.WriteAllBytes(path, bytes, conflict);
        FilePath = Path.GetFullPath(path);
        _destinationStream = null;
        return writer.Completed(result, Messages.Count, FilePath);
    }

    /// <summary>Saves the mailbox to a stream, which stays open. The associated file does not change.</summary>
    /// <param name="stream">Writable destination stream.</param>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written and what could not be kept.</returns>
    public EmailSaveReport Save(Stream stream, EmailMailboxSaveOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(stream);
        if (!stream.CanWrite) throw new ArgumentException("The stream must be writable.", nameof(stream));
        byte[] bytes = Encode(EmailMailboxSaveOptions.Snapshot(options), cancellationToken, out EmailMailboxWriter writer, out EmailSaveReport result);
        OfficeStreamWriter.WriteAllBytes(stream, bytes, cancellationToken);
        return writer.Completed(result, Messages.Count);
    }

    /// <summary>Asynchronously saves the mailbox back to the file it was opened from.</summary>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written and what could not be kept.</returns>
    public Task<EmailSaveReport> SaveAsync(EmailMailboxSaveOptions? options = null, CancellationToken cancellationToken = default) =>
        _destinationStream is { } stream
            ? SaveAsync(stream, options, cancellationToken)
            : SaveAsync(FilePath ?? throw new InvalidOperationException("The mailbox has no associated file. Pass a path or a stream."), options, cancellationToken);

    /// <summary>Asynchronously saves the mailbox to a file, which becomes the associated file.</summary>
    /// <param name="path">Destination path.</param>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written and what could not be kept.</returns>
    public async Task<EmailSaveReport> SaveAsync(string path, EmailMailboxSaveOptions? options = null, CancellationToken cancellationToken = default) {
        OfficeIMO.Core.Internal.OfficeDestinationFormat.RequireExtension(path, "mailbox", new[] { ".mbox", ".mbx" }, FilePath);
        ArgumentNullException.ThrowIfNull(path);
        EmailMailboxSaveOptions effective = EmailMailboxSaveOptions.Snapshot(options);
        OfficeFileCommit.ConflictPolicy conflict = OfficeFileCommit.ForSave(effective.FileConflict, nameof(effective.FileConflict), path);
        byte[] bytes = Encode(effective, cancellationToken, out EmailMailboxWriter writer, out EmailSaveReport result);
        await OfficeFileCommit.WriteAllBytesAsync(path, bytes, conflict, cancellationToken).ConfigureAwait(false);
        FilePath = Path.GetFullPath(path);
        _destinationStream = null;
        return writer.Completed(result, Messages.Count, FilePath);
    }

    /// <summary>Asynchronously saves the mailbox to a stream, which stays open. The associated file does not change.</summary>
    /// <param name="stream">Writable destination stream.</param>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written and what could not be kept.</returns>
    public async Task<EmailSaveReport> SaveAsync(Stream stream, EmailMailboxSaveOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(stream);
        if (!stream.CanWrite) throw new ArgumentException("The stream must be writable.", nameof(stream));
        byte[] bytes = Encode(EmailMailboxSaveOptions.Snapshot(options), cancellationToken, out EmailMailboxWriter writer, out EmailSaveReport result);
        await OfficeStreamWriter.WriteAllBytesAsync(stream, bytes, cancellationToken).ConfigureAwait(false);
        return writer.Completed(result, Messages.Count);
    }

    /// <summary>Returns the mailbox as mbox bytes.</summary>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the encoding.</param>
    public byte[] ToBytes(EmailMailboxSaveOptions? options = null, CancellationToken cancellationToken = default) {
        if (options?.OnReport is { } onReport) return OfficeReportDelivery.Bytes(onReport, output => Save(output, options, cancellationToken));
        byte[] bytes = Encode(EmailMailboxSaveOptions.Snapshot(options), cancellationToken, out EmailMailboxWriter writer, out EmailSaveReport result);
        writer.Completed(result, Messages.Count);
        return bytes;
    }

    private byte[] Encode(EmailMailboxSaveOptions options, CancellationToken cancellationToken, out EmailMailboxWriter writer, out EmailSaveReport result) {
        writer = new EmailMailboxWriter(options);
        byte[] bytes = writer.ToBytes(this, out result, cancellationToken);
        result.ThrowIfFailed("The mailbox could not be saved");
        cancellationToken.ThrowIfCancellationRequested();
        return bytes;
    }

    private static EmailMailbox RequireMailbox(EmailMailboxReadResult result, EmailMailboxLoadOptions? options, string? path = null) {
        options?.OnReport?.Invoke(new EmailLoadReport(EmailFileFormat.Mbox, result.Diagnostics, result.BytesRead, result.Mailbox.Messages.Count));
        // One damaged message is reported and does not reject the others.
        EmailDiagnostic? error = result.Diagnostics.FirstOrDefault(diagnostic =>
            diagnostic.Severity == OfficeDiagnosticSeverity.Error &&
            (diagnostic.LimitName != null || !result.Mailbox.Messages.Any(entry => EmailDocument.HoldsMessage(entry.Document))));
        if (error != null) {
            throw new InvalidDataException("The mailbox could not be loaded: " + error.Code + ": " + error.Message);
        }
        if (path != null) result.Mailbox.FilePath = Path.GetFullPath(path);
        return result.Mailbox;
    }
}
