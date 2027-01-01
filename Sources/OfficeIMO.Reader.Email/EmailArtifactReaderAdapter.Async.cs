using OfficeIMO.Email;

namespace OfficeIMO.Reader.Email;

internal static partial class EmailArtifactReaderAdapter {
    internal static Task<OfficeDocumentReadResult> ReadDocumentAsync(string path, ReaderOptions readerOptions,
        ReaderEmailOptions options, CancellationToken cancellationToken, bool mailboxSource = false) =>
        ReadDocumentPathAsync(path, readerOptions, options, mailboxSource ? ReaderInputKind.Email : null, cancellationToken);

    internal static Task<OfficeDocumentReadResult> ReadCalendarDocumentAsync(string path, ReaderOptions readerOptions,
        ReaderEmailOptions options, CancellationToken cancellationToken) =>
        ReadDocumentPathAsync(path, readerOptions, options, ReaderInputKind.Calendar, cancellationToken);

    internal static Task<OfficeDocumentReadResult> ReadVCardDocumentAsync(string path, ReaderOptions readerOptions,
        ReaderEmailOptions options, CancellationToken cancellationToken) =>
        ReadDocumentPathAsync(path, readerOptions, options, ReaderInputKind.VCard, cancellationToken);

    internal static Task<OfficeDocumentReadResult> ReadCalendarDocumentAsync(Stream stream, string? sourceName,
        ReaderOptions readerOptions, ReaderEmailOptions options, CancellationToken cancellationToken) =>
        ReadDocumentAsyncCore(stream, sourceName ?? "calendar.ics", readerOptions, options, false, ReaderInputKind.Calendar, cancellationToken);

    internal static Task<OfficeDocumentReadResult> ReadVCardDocumentAsync(Stream stream, string? sourceName,
        ReaderOptions readerOptions, ReaderEmailOptions options, CancellationToken cancellationToken) =>
        ReadDocumentAsyncCore(stream, sourceName ?? "contact.vcf", readerOptions, options, false, ReaderInputKind.VCard, cancellationToken);

    private static async Task<OfficeDocumentReadResult> ReadDocumentPathAsync(string path, ReaderOptions readerOptions,
        ReaderEmailOptions options, ReaderInputKind? selectedKind, CancellationToken cancellationToken) {
        string extension = Path.GetExtension(path).ToLowerInvariant();
        bool contentLines = selectedKind is ReaderInputKind.Calendar or ReaderInputKind.VCard ||
                            selectedKind == null && (IsCalendar(extension) || IsVCard(extension));
        using var stream = new FileStream(path, FileMode.Open, FileAccess.Read,
            contentLines ? FileShare.ReadWrite | FileShare.Delete : FileShare.Read,
            81920, FileOptions.Asynchronous | FileOptions.SequentialScan);
        return await ReadDocumentAsyncCore(stream, path, readerOptions, options, true, selectedKind, cancellationToken).ConfigureAwait(false);
    }

    internal static Task<OfficeDocumentReadResult> ReadDocumentAsync(Stream stream, string? sourceName,
        ReaderOptions readerOptions, ReaderEmailOptions options, CancellationToken cancellationToken, bool mailboxSource = false) =>
        ReadDocumentAsyncCore(stream, sourceName, readerOptions, options, false, mailboxSource ? ReaderInputKind.Email : null, cancellationToken);

    private static async Task<OfficeDocumentReadResult> ReadDocumentAsyncCore(Stream stream, string? sourceName,
        ReaderOptions readerOptions, ReaderEmailOptions options, bool pathSource,
        ReaderInputKind? selectedKind, CancellationToken cancellationToken) {
        string logicalName = string.IsNullOrWhiteSpace(sourceName) ? selectedKind == ReaderInputKind.Email ? "mailbox.mbox" : "message.eml" : sourceName!.Trim();
        string extension = Path.GetExtension(logicalName).ToLowerInvariant();
        OfficeDocumentReadResult result;
        if (selectedKind is ReaderInputKind.Calendar or ReaderInputKind.VCard ||
            selectedKind == null && (IsCalendar(extension) || IsVCard(extension))) {
            ContentLineLoadOptions contentOptions = EffectiveContentLineOptions(options, readerOptions, out List<OfficeDiagnostic> problems);
            bool vcard = selectedKind.HasValue ? selectedKind == ReaderInputKind.VCard : IsVCard(extension);
            IReadOnlyList<EmailContentLineProjection.Line> lines = vcard
                ? ReadLines(await VCardDocument.LoadAsync(stream, contentOptions, cancellationToken).ConfigureAwait(false), cancellationToken)
                : ReadLines(await IcsDocument.LoadAsync(stream, contentOptions, cancellationToken).ConfigureAwait(false), cancellationToken);
            ReaderInputKind kind = vcard ? ReaderInputKind.VCard : ReaderInputKind.Calendar;
            result = WithProblems(DocumentReaderEngine.CreateDocumentResult(ChunkLines(lines, logicalName, kind, readerOptions.MaxChars).ToArray(), kind, null,
                new[] { vcard ? OfficeDocumentReaderBuilderEmailExtensions.VCardHandlerId : OfficeDocumentReaderBuilderEmailExtensions.CalendarHandlerId }), problems, logicalName);
        } else if (selectedKind == ReaderInputKind.Email || IsMailbox(extension)) {
            EmailMailboxLoadOptions mailboxOptions = EffectiveMailboxOptions(options, readerOptions);
            EmailMailboxReadResult mailbox = await new EmailMailboxReader(mailboxOptions)
                .ReadAsync(stream, cancellationToken).ConfigureAwait(false);
            result = pathSource
                ? EmailReaderProjection.ProjectMailboxToPathResult(mailbox, logicalName, readerOptions, cancellationToken, computeSourceHash: false,
                    messageOptions: mailboxOptions.LoadOptions, concealedTextPolicy: options.ConcealedTextPolicy)
                : EmailReaderProjection.ProjectMailboxToStreamResult(mailbox, logicalName, stream, readerOptions, cancellationToken, computeSourceHash: false,
                    messageOptions: mailboxOptions.LoadOptions, concealedTextPolicy: options.ConcealedTextPolicy);
        } else {
            EmailLoadOptions messageOptions = EffectiveMessageOptions(options, readerOptions);
            using EmailReadResult read = await new EmailDocumentReader(messageOptions)
                .ReadDocumentAsync(stream, logicalName, cancellationToken).ConfigureAwait(false);
            result = pathSource
                ? EmailReaderProjection.ProjectEmailDocumentsToPathResult(new[] { read.Document },
                    new string?[] { logicalName }, read.Diagnostics, read.Document.Format, logicalName, logicalName,
                    readerOptions, cancellationToken, computeSourceHash: false,
                    messageOptions: messageOptions, concealedTextPolicy: options.ConcealedTextPolicy)
                : EmailReaderProjection.ProjectEmailDocumentsToStreamResult(new[] { read.Document },
                    new string?[] { logicalName }, read.Diagnostics, read.Document.Format, logicalName, stream,
                    readerOptions, cancellationToken, computeSourceHash: false,
                    messageOptions: messageOptions, concealedTextPolicy: options.ConcealedTextPolicy);
        }
        return result;
    }

}
