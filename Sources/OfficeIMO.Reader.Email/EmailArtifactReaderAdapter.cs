using OfficeIMO.Email;

namespace OfficeIMO.Reader.Email;

internal static partial class EmailArtifactReaderAdapter {
    internal static ReaderEmailOptions Clone(ReaderEmailOptions? source) {
        EmailConcealedTextPolicy concealedPolicy = source?.ConcealedTextPolicy ?? EmailConcealedTextPolicy.Preserve;
        EmailLoadOptions message = CloneMessage(source?.MessageOptions ?? EmailLoadOptions.Defaults,
            source?.IncludeAttachmentContent ?? true);
        EmailMailboxLoadOptions mailboxSource = source?.MailboxOptions ?? EmailMailboxLoadOptions.Defaults;
        EmailMailboxLoadOptions mailbox = new EmailMailboxLoadOptions {
            MaxInputBytes = mailboxSource.MaxInputBytes,
            LoadOptions = CloneMessage(mailboxSource.LoadOptions, source?.IncludeAttachmentContent ?? true),
            MboxVariant = mailboxSource.MboxVariant,
            MaxItems = mailboxSource.MaxItems
        };
        ContentLineLoadOptions lines = CloneContentLines(source?.ContentLineOptions ?? ContentLineLoadOptions.Defaults);
        return new ReaderEmailOptions {
            ConcealedTextPolicy = concealedPolicy,
            MessageOptions = message,
            MailboxOptions = mailbox,
            ContentLineOptions = lines,
            IncludeAttachmentContent = source?.IncludeAttachmentContent ?? true
        };
    }

    internal static OfficeDocumentReadResult ReadDocument(string path, ReaderOptions readerOptions, ReaderEmailOptions options, CancellationToken cancellationToken, bool mailboxSource = false) {
        string extension = Path.GetExtension(path).ToLowerInvariant();
        if (!mailboxSource && (IsCalendar(extension) || IsVCard(extension))) {
            using var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete);
            return ReadContentLines(stream, path, extension, readerOptions, options, cancellationToken);
        }
        if (mailboxSource || IsMailbox(extension)) {
            EmailMailboxLoadOptions mailboxOptions = EffectiveMailboxOptions(options, readerOptions);
            EmailMailboxReadResult mailbox = new EmailMailboxReader(mailboxOptions).Read(path, cancellationToken);
            return EmailReaderProjection.ProjectMailboxToPathResult(mailbox, path, readerOptions, cancellationToken, computeSourceHash: false,
                messageOptions: mailboxOptions.LoadOptions, concealedTextPolicy: options.ConcealedTextPolicy);
        }
        EmailLoadOptions messageOptions = EffectiveMessageOptions(options, readerOptions);
        using EmailReadResult result = new EmailDocumentReader(messageOptions).ReadDocument(path, cancellationToken);
        return EmailReaderProjection.ProjectEmailDocumentsToPathResult(
            new[] { result.Document }, new string?[] { path }, result.Diagnostics, result.Document.Format,
            path, path, readerOptions, cancellationToken, computeSourceHash: false,
            messageOptions: messageOptions, concealedTextPolicy: options.ConcealedTextPolicy);
    }

    internal static OfficeDocumentReadResult ReadDocument(Stream stream, string? sourceName, ReaderOptions readerOptions, ReaderEmailOptions options, CancellationToken cancellationToken, bool mailboxSource = false) {
        string logicalName = string.IsNullOrWhiteSpace(sourceName) ? mailboxSource ? "mailbox.mbox" : "message.eml" : sourceName!.Trim();
        string extension = Path.GetExtension(logicalName).ToLowerInvariant();
        if (!mailboxSource && (IsCalendar(extension) || IsVCard(extension))) {
            return ReadContentLines(stream, logicalName, extension, readerOptions, options, cancellationToken);
        }
        if (mailboxSource || IsMailbox(extension)) {
            EmailMailboxLoadOptions mailboxOptions = EffectiveMailboxOptions(options, readerOptions);
            EmailMailboxReadResult mailbox = new EmailMailboxReader(mailboxOptions).Read(stream, cancellationToken);
            return EmailReaderProjection.ProjectMailboxToStreamResult(mailbox, logicalName, stream, readerOptions, cancellationToken, computeSourceHash: false,
                messageOptions: mailboxOptions.LoadOptions, concealedTextPolicy: options.ConcealedTextPolicy);
        }
        EmailLoadOptions messageOptions = EffectiveMessageOptions(options, readerOptions);
        using EmailReadResult result = new EmailDocumentReader(messageOptions).ReadDocument(stream, logicalName, cancellationToken);
        return EmailReaderProjection.ProjectEmailDocumentsToStreamResult(
            new[] { result.Document }, new string?[] { logicalName }, result.Diagnostics, result.Document.Format,
            logicalName, stream, readerOptions, cancellationToken, computeSourceHash: false,
            messageOptions: messageOptions, concealedTextPolicy: options.ConcealedTextPolicy);
    }

    internal static OfficeDocumentReadResult ReadCalendarDocument(string path, ReaderOptions readerOptions, ReaderEmailOptions options, CancellationToken cancellationToken) {
        using var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete);
        return ReadContentLines(stream, path, ".ics", readerOptions, options, cancellationToken);
    }

    internal static OfficeDocumentReadResult ReadCalendarDocument(Stream stream, string? sourceName, ReaderOptions readerOptions, ReaderEmailOptions options, CancellationToken cancellationToken) =>
        ReadContentLines(stream, string.IsNullOrWhiteSpace(sourceName) ? "calendar.ics" : sourceName!, ".ics", readerOptions, options, cancellationToken);

    internal static OfficeDocumentReadResult ReadVCardDocument(string path, ReaderOptions readerOptions, ReaderEmailOptions options, CancellationToken cancellationToken) {
        using var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete);
        return ReadContentLines(stream, path, ".vcf", readerOptions, options, cancellationToken);
    }

    internal static OfficeDocumentReadResult ReadVCardDocument(Stream stream, string? sourceName, ReaderOptions readerOptions, ReaderEmailOptions options, CancellationToken cancellationToken) =>
        ReadContentLines(stream, string.IsNullOrWhiteSpace(sourceName) ? "contact.vcf" : sourceName!, ".vcf", readerOptions, options, cancellationToken);

    private static OfficeDocumentReadResult ReadContentLines(Stream stream, string sourceName, string extension, ReaderOptions readerOptions, ReaderEmailOptions options, CancellationToken cancellationToken) {
        ContentLineLoadOptions contentOptions = EffectiveContentLineOptions(options, readerOptions, out List<OfficeDiagnostic> problems);
        IReadOnlyList<EmailContentLineProjection.Line> lines;
        ReaderInputKind kind;
        string capability;
        if (IsVCard(extension)) {
            lines = ReadLines(VCardDocument.Load(stream, contentOptions, cancellationToken), cancellationToken);
            kind = ReaderInputKind.VCard;
            capability = OfficeDocumentReaderBuilderEmailExtensions.VCardHandlerId;
        } else {
            lines = ReadLines(IcsDocument.Load(stream, contentOptions, cancellationToken), cancellationToken);
            kind = ReaderInputKind.Calendar;
            capability = OfficeDocumentReaderBuilderEmailExtensions.CalendarHandlerId;
        }
        ReaderChunk[] chunks = ChunkLines(lines, sourceName, kind, readerOptions.MaxChars).ToArray();
        return WithProblems(DocumentReaderEngine.CreateDocumentResult(chunks, kind, null,
            new[] { capability }), problems, sourceName);
    }

    /// <summary>Adds what the calendar or contact reader left out of the source.</summary>
    private static OfficeDocumentReadResult WithProblems(OfficeDocumentReadResult result, IReadOnlyList<OfficeDiagnostic> problems, string sourceName) {
        if (problems.Count == 0) return result;
        ReaderChunk? first = result.Chunks.FirstOrDefault();
        if (first != null) first.Warnings = (first.Warnings ?? Array.Empty<string>()).Concat(problems.Select(static problem => problem.Message)).ToArray();
        result.Diagnostics = result.Diagnostics.Concat(problems.Select(problem => new OfficeDocumentDiagnostic {
            Severity = problem.Severity, Category = OfficeDocumentDiagnosticCategory.Content, Code = problem.Code, Message = problem.Message,
            Source = "OfficeIMO.Reader.Email", IsRecoverable = true, Location = new ReaderLocation { Path = sourceName }
        })).ToArray();
        return result;
    }

    private static IReadOnlyList<EmailContentLineProjection.Line> ReadLines(VCardDocument document, CancellationToken cancellationToken) =>
        EmailContentLineProjection.Create(document.Cards, () => document.ToVCard(cancellationToken: cancellationToken), cancellationToken);

    private static IReadOnlyList<EmailContentLineProjection.Line> ReadLines(IcsDocument document, CancellationToken cancellationToken) =>
        EmailContentLineProjection.Create(document.Calendars, () => document.ToIcs(cancellationToken: cancellationToken), cancellationToken);

    /// <summary>Puts as many whole lines into a chunk as fit, both as text and as Markdown, and cuts only a longer line.</summary>
    private static List<ReaderChunk> ChunkLines(IReadOnlyList<EmailContentLineProjection.Line> lines, string sourceName, ReaderInputKind kind, int maxChars) {
        int limit = Math.Max(256, maxChars);
        var chunks = new List<ReaderChunk>();
        var text = new StringBuilder();
        var markdown = new StringBuilder();
        foreach (EmailContentLineProjection.Line line in lines) {
            if (text.Length + line.Text.Length > limit || markdown.Length + line.Markdown.Length > limit) Flush();
            if (line.Text.Length <= limit && line.Markdown.Length <= limit) {
                text.Append(line.Text);
                markdown.Append(line.Markdown);
                continue;
            }
            IReadOnlyList<string> textParts = DocumentReaderEngine.SplitAdapterProjection(line.Text, limit);
            IReadOnlyList<string> markdownParts = DocumentReaderEngine.SplitAdapterProjection(line.Markdown, limit);
            for (int part = 0; part < Math.Max(textParts.Count, markdownParts.Count); part++) {
                if (part < textParts.Count) text.Append(textParts[part]);
                if (part < markdownParts.Count) markdown.Append(markdownParts[part]);
                Flush();
            }
        }
        Flush();
        return chunks;

        void Flush() {
            if (text.Length == 0 && markdown.Length == 0) return;
            int index = chunks.Count;
            chunks.Add(new ReaderChunk {
                Id = $"{(kind == ReaderInputKind.VCard ? "vcard" : "calendar")}:{Path.GetFileName(sourceName)}:{index.ToString("D4", CultureInfo.InvariantCulture)}",
                Kind = kind,
                Location = new ReaderLocation { Path = sourceName, BlockIndex = index, SourceBlockIndex = index, SourceBlockKind = kind == ReaderInputKind.VCard ? "vcard" : "icalendar" },
                Text = text.ToString(),
                Markdown = markdown.ToString(),
                ContinuesPreviousChunk = index > 0
            });
            text.Clear();
            markdown.Clear();
        }
    }

    private static EmailLoadOptions EffectiveMessageOptions(ReaderEmailOptions options, ReaderOptions readerOptions) =>
        EffectiveMessageOptions(options.MessageOptions ?? EmailLoadOptions.Defaults, options.IncludeAttachmentContent, readerOptions);

    private static EmailLoadOptions EffectiveMessageOptions(EmailLoadOptions source, bool includeAttachmentContent, ReaderOptions readerOptions) {
        long max = readerOptions.MaxInputBytes.HasValue ? Math.Min(source.MaxInputBytes, readerOptions.MaxInputBytes.Value) : source.MaxInputBytes;
        return CloneMessage(source, includeAttachmentContent, max);
    }

    private static EmailMailboxLoadOptions EffectiveMailboxOptions(ReaderEmailOptions options, ReaderOptions readerOptions) {
        EmailMailboxLoadOptions source = options.MailboxOptions ?? EmailMailboxLoadOptions.Defaults;
        long max = readerOptions.MaxInputBytes.HasValue ? Math.Min(source.MaxInputBytes, readerOptions.MaxInputBytes.Value) : source.MaxInputBytes;
        return new EmailMailboxLoadOptions {
            MaxInputBytes = max,
            LoadOptions = EffectiveMessageOptions(source.LoadOptions, options.IncludeAttachmentContent, readerOptions),
            MboxVariant = source.MboxVariant,
            MaxItems = source.MaxItems
        };
    }

    private static ContentLineLoadOptions EffectiveContentLineOptions(ReaderEmailOptions options, ReaderOptions readerOptions, out List<OfficeDiagnostic> problems) {
        ContentLineLoadOptions source = options.ContentLineOptions ?? ContentLineLoadOptions.Defaults;
        long max = readerOptions.MaxInputBytes.HasValue ? Math.Min(source.MaxInputBytes, readerOptions.MaxInputBytes.Value) : source.MaxInputBytes;
        ContentLineLoadOptions effective = CloneContentLines(source);
        effective.MaxInputBytes = max;
        var found = problems = new List<OfficeDiagnostic>();
        effective.OnReport = report => found.AddRange(report.Diagnostics);
        return effective;
    }

    private static EmailLoadOptions CloneMessage(EmailLoadOptions source, bool includeAttachmentContent, long? maxInputBytes = null) => new EmailLoadOptions {
        MaxInputBytes = maxInputBytes ?? source.MaxInputBytes,
        MaxHeaderBytes = source.MaxHeaderBytes,
        MaxHeaders = source.MaxHeaders,
        MaxParts = source.MaxParts,
        MaxMimeDepth = source.MaxMimeDepth,
        MaxAttachmentBytes = source.MaxAttachmentBytes,
        MaxTotalAttachmentBytes = source.MaxTotalAttachmentBytes,
        MaxNestedMessageDepth = source.MaxNestedMessageDepth,
        IncludeAttachmentContent = includeAttachmentContent,
        PreserveRawSource = source.PreserveRawSource,
        MaxCompoundDirectoryEntries = source.MaxCompoundDirectoryEntries,
        MaxMapiProperties = source.MaxMapiProperties,
        MaxDecodedPropertyBytes = source.MaxDecodedPropertyBytes,
        MaxTnefAttributes = source.MaxTnefAttributes,
        MaxAttachments = source.MaxAttachments,
        IncludeEmbeddedMessages = source.IncludeEmbeddedMessages
    };

    private static ContentLineLoadOptions CloneContentLines(ContentLineLoadOptions source) => new ContentLineLoadOptions {
        MaxInputBytes = source.MaxInputBytes,
        MaxUnfoldedLineBytes = source.MaxUnfoldedLineBytes,
        MaxComponents = source.MaxComponents,
        MaxProperties = source.MaxProperties,
        MaxNestingDepth = source.MaxNestingDepth,
        Encoding = source.Encoding,
        StrictParsing = source.StrictParsing
    };

    private static bool IsMailbox(string extension) => extension is ".mbox" or ".mbx";
    private static bool IsCalendar(string extension) => extension is ".ics" or ".ical" or ".ifb" or ".vcs";
    private static bool IsVCard(string extension) => extension is ".vcf" or ".vcard";
}
