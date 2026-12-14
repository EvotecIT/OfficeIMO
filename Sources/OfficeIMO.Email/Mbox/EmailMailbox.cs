using OfficeIMO.Core.Internal;

namespace OfficeIMO.Email;

/// <summary>Supported Unix mailbox escaping conventions.</summary>
public enum MboxVariant {
    /// <summary>Detect mboxo or mboxrd escaping while reading.</summary>
    Auto = 0,
    /// <summary>Escape only body lines that begin with "From ".</summary>
    Mboxo = 1,
    /// <summary>Escape every body line matching one or more angle brackets followed by "From ".</summary>
    Mboxrd = 2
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
public sealed class EmailMailbox {
    private readonly List<EmailMailboxEntry> _messages = new List<EmailMailboxEntry>();

    /// <summary>Ordered mailbox messages.</summary>
    public IList<EmailMailboxEntry> Messages => _messages;

    /// <summary>Gets the file this mailbox was loaded from or last saved to, or null.</summary>
    public string? FilePath { get; internal set; }

    /// <summary>Loads an mbox mailbox from a file.</summary>
    public static EmailMailbox Load(string path, EmailMailboxLoadOptions? options = null, CancellationToken cancellationToken = default) =>
        OfficeInvalidFile.Read(OfficeLimitOwners.Email, () => RequireMailbox(new EmailMailboxReader(options ?? EmailMailboxLoadOptions.Default).Read(path, cancellationToken), path));

    /// <summary>Loads an mbox mailbox from memory.</summary>
    public static EmailMailbox Load(byte[] bytes, EmailMailboxLoadOptions? options = null, CancellationToken cancellationToken = default) =>
        OfficeInvalidFile.Read(OfficeLimitOwners.Email, () => RequireMailbox(new EmailMailboxReader(options ?? EmailMailboxLoadOptions.Default).Read(bytes, cancellationToken)));

    /// <summary>Loads from the beginning of a seekable caller-owned stream and restores its position; non-seekable streams are read forward.</summary>
    public static EmailMailbox Load(Stream stream, EmailMailboxLoadOptions? options = null, CancellationToken cancellationToken = default) =>
        OfficeInvalidFile.Read(OfficeLimitOwners.Email, () => RequireMailbox(new EmailMailboxReader(options ?? EmailMailboxLoadOptions.Default).Read(stream, cancellationToken)));

    /// <summary>Asynchronously loads an mbox mailbox from a file.</summary>
    public static Task<EmailMailbox> LoadAsync(string path, EmailMailboxLoadOptions? options = null, CancellationToken cancellationToken = default) =>
        OfficeInvalidFile.ReadAsync(OfficeLimitOwners.Email, async () => RequireMailbox(await new EmailMailboxReader(options ?? EmailMailboxLoadOptions.Default).ReadAsync(path, cancellationToken).ConfigureAwait(false), path));

    /// <summary>Asynchronously loads from the beginning of a seekable caller-owned stream and restores its position; non-seekable streams are read forward.</summary>
    public static Task<EmailMailbox> LoadAsync(Stream stream, EmailMailboxLoadOptions? options = null, CancellationToken cancellationToken = default) =>
        OfficeInvalidFile.ReadAsync(OfficeLimitOwners.Email, async () => RequireMailbox(await new EmailMailboxReader(options ?? EmailMailboxLoadOptions.Default).ReadAsync(stream, cancellationToken).ConfigureAwait(false)));

    /// <summary>Saves the mailbox back to the file it was opened from.</summary>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written and what could not be kept.</returns>
    public EmailWriteResult Save(EmailMailboxSaveOptions? options = null, CancellationToken cancellationToken = default) =>
        Save(FilePath ?? throw new InvalidOperationException("The mailbox has no associated file. Pass a path or a stream."), options, cancellationToken);

    /// <summary>Saves the mailbox to a file, which becomes the associated file.</summary>
    /// <param name="path">Destination path.</param>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written and what could not be kept.</returns>
    public EmailWriteResult Save(string path, EmailMailboxSaveOptions? options = null, CancellationToken cancellationToken = default) {
        OfficeIMO.Core.Internal.OfficeDestinationFormat.RequireExtension(path, "mailbox", new[] { ".mbox", ".mbx" }, FilePath);
        ArgumentNullException.ThrowIfNull(path);
        EmailMailboxSaveOptions effective = EmailMailboxSaveOptions.Snapshot(options);
        OfficeFileCommit.ConflictPolicy conflict = OfficeFileCommit.ForSave(effective.FileConflict, nameof(effective.FileConflict), path);
        byte[] bytes = Encode(effective, cancellationToken, out EmailMailboxWriter writer, out EmailWriteResult result);
        OfficeFileCommit.WriteAllBytes(path, bytes, conflict);
        FilePath = Path.GetFullPath(path);
        return writer.Completed(result, Messages.Count, FilePath);
    }

    /// <summary>Saves the mailbox to a stream, which stays open. The associated file does not change.</summary>
    /// <param name="stream">Writable destination stream.</param>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written and what could not be kept.</returns>
    public EmailWriteResult Save(Stream stream, EmailMailboxSaveOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(stream);
        if (!stream.CanWrite) throw new ArgumentException("The stream must be writable.", nameof(stream));
        byte[] bytes = Encode(EmailMailboxSaveOptions.Snapshot(options), cancellationToken, out EmailMailboxWriter writer, out EmailWriteResult result);
        OfficeStreamWriter.WriteAllBytes(stream, bytes, cancellationToken);
        return writer.Completed(result, Messages.Count);
    }

    /// <summary>Asynchronously saves the mailbox back to the file it was opened from.</summary>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written and what could not be kept.</returns>
    public Task<EmailWriteResult> SaveAsync(EmailMailboxSaveOptions? options = null, CancellationToken cancellationToken = default) =>
        SaveAsync(FilePath ?? throw new InvalidOperationException("The mailbox has no associated file. Pass a path or a stream."), options, cancellationToken);

    /// <summary>Asynchronously saves the mailbox to a file, which becomes the associated file.</summary>
    /// <param name="path">Destination path.</param>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written and what could not be kept.</returns>
    public async Task<EmailWriteResult> SaveAsync(string path, EmailMailboxSaveOptions? options = null, CancellationToken cancellationToken = default) {
        OfficeIMO.Core.Internal.OfficeDestinationFormat.RequireExtension(path, "mailbox", new[] { ".mbox", ".mbx" }, FilePath);
        ArgumentNullException.ThrowIfNull(path);
        EmailMailboxSaveOptions effective = EmailMailboxSaveOptions.Snapshot(options);
        OfficeFileCommit.ConflictPolicy conflict = OfficeFileCommit.ForSave(effective.FileConflict, nameof(effective.FileConflict), path);
        byte[] bytes = Encode(effective, cancellationToken, out EmailMailboxWriter writer, out EmailWriteResult result);
        await OfficeFileCommit.WriteAllBytesAsync(path, bytes, conflict, cancellationToken).ConfigureAwait(false);
        FilePath = Path.GetFullPath(path);
        return writer.Completed(result, Messages.Count, FilePath);
    }

    /// <summary>Asynchronously saves the mailbox to a stream, which stays open. The associated file does not change.</summary>
    /// <param name="stream">Writable destination stream.</param>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written and what could not be kept.</returns>
    public async Task<EmailWriteResult> SaveAsync(Stream stream, EmailMailboxSaveOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(stream);
        if (!stream.CanWrite) throw new ArgumentException("The stream must be writable.", nameof(stream));
        byte[] bytes = Encode(EmailMailboxSaveOptions.Snapshot(options), cancellationToken, out EmailMailboxWriter writer, out EmailWriteResult result);
        await OfficeStreamWriter.WriteAllBytesAsync(stream, bytes, cancellationToken).ConfigureAwait(false);
        return writer.Completed(result, Messages.Count);
    }

    /// <summary>Returns the mailbox as mbox bytes.</summary>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the encoding.</param>
    public byte[] ToBytes(EmailMailboxSaveOptions? options = null, CancellationToken cancellationToken = default) {
        if (options?.OnReport is { } onReport) return OfficeReportDelivery.Bytes(onReport, output => Save(output, options, cancellationToken));
        byte[] bytes = Encode(EmailMailboxSaveOptions.Snapshot(options), cancellationToken, out EmailMailboxWriter writer, out EmailWriteResult result);
        writer.Completed(result, Messages.Count);
        return bytes;
    }

    /// <summary>Returns the mailbox as a new stream positioned at the beginning.</summary>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the encoding.</param>
    public MemoryStream ToStream(EmailMailboxSaveOptions? options = null, CancellationToken cancellationToken = default) => new(ToBytes(options, cancellationToken));

    private byte[] Encode(EmailMailboxSaveOptions options, CancellationToken cancellationToken, out EmailMailboxWriter writer, out EmailWriteResult result) {
        writer = new EmailMailboxWriter(options);
        byte[] bytes = writer.ToBytes(this, out result, cancellationToken);
        result.ThrowIfFailed("The mailbox could not be saved");
        cancellationToken.ThrowIfCancellationRequested();
        return bytes;
    }

    private static EmailMailbox RequireMailbox(EmailMailboxReadResult result, string? path = null) {
        EmailDiagnostic? error = result.Diagnostics.FirstOrDefault(static diagnostic =>
            diagnostic.Severity == EmailDiagnosticSeverity.Error);
        if (error != null) {
            throw new InvalidDataException("The mailbox could not be loaded: " + error.Code + ": " + error.Message);
        }
        if (path != null) result.Mailbox.FilePath = Path.GetFullPath(path);
        return result.Mailbox;
    }
}
