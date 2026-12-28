using OfficeIMO.Core.Internal;

namespace OfficeIMO.Email;

/// <summary>Reads bounded email and Outlook artifacts into the shared <see cref="EmailDocument"/> model.</summary>
internal sealed partial class EmailDocumentReader {
    private static readonly byte[] CompoundSignature = { 0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1 };
    private static readonly byte[] TnefSignature = { 0x78, 0x9F, 0x3E, 0x22 };
    private readonly EmailLoadOptions _options;

    /// <summary>Creates a reader with the default bounded policy.</summary>
    public EmailDocumentReader() : this(new EmailLoadOptions()) { }

    /// <summary>Creates a reader with an immutable bounded policy.</summary>
    public EmailDocumentReader(EmailLoadOptions options) {
        _options = (options ?? throw new ArgumentNullException(nameof(options))).Validated();
    }

    /// <summary>Reader policy used by this instance.</summary>
    public EmailLoadOptions Options => _options;

    /// <summary>Reads an artifact from a file.</summary>
    public EmailReadResult ReadDocument(string path, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(path);
        using (FileStream stream = File.OpenRead(path)) return ReadDocument(stream, path, cancellationToken);
    }

    /// <summary>Reads an artifact from memory.</summary>
    public EmailReadResult ReadDocument(byte[] data, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(data);
        cancellationToken.ThrowIfCancellationRequested();
        if (data.LongLength > _options.MaxInputBytes) {
            throw EmailLimit.Exceeded(nameof(EmailLoadOptions.MaxInputBytes), data.LongLength, _options.MaxInputBytes);
        }
        return Parse(data, cancellationToken, ownsData: false);
    }

    /// <summary>Reads bytes that nobody changes afterwards, so the document can refer to them instead of copying them.</summary>
    internal EmailReadResult ReadOwned(byte[] data, CancellationToken cancellationToken) => Parse(data, cancellationToken, ownsData: true);

    /// <summary>
    /// Reads an artifact from memory and uses the logical source name to distinguish extension-defined formats such
    /// as an Outlook template (<c>.oft</c>) from an Outlook message (<c>.msg</c>).
    /// </summary>
    public EmailReadResult ReadDocument(byte[] data, string? sourceName,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(data);
        cancellationToken.ThrowIfCancellationRequested();
        if (data.LongLength > _options.MaxInputBytes) {
            throw EmailLimit.Exceeded(nameof(EmailLoadOptions.MaxInputBytes), data.LongLength,
                _options.MaxInputBytes);
        }
        return Parse(data, cancellationToken, ownsData: false, sourceName: sourceName);
    }

    /// <summary>
    /// Reads a complete artifact without closing the stream. Seekable streams are read from the beginning and
    /// restored to their original position; non-seekable streams are read forward from their current position.
    /// </summary>
    public EmailReadResult ReadDocument(Stream stream, CancellationToken cancellationToken = default) {
        return Parse(EmailByteReader.ReadAll(stream, _options.MaxInputBytes, cancellationToken), cancellationToken,
            ownsData: true);
    }

    /// <summary>
    /// Reads an artifact without closing the stream and uses the logical source name to distinguish
    /// extension-defined formats such as <c>.oft</c>.
    /// </summary>
    public EmailReadResult ReadDocument(Stream stream, string? sourceName,
        CancellationToken cancellationToken = default) {
        return Parse(EmailByteReader.ReadAll(stream, _options.MaxInputBytes, cancellationToken), cancellationToken,
            ownsData: true, sourceName: sourceName);
    }

    /// <summary>
    /// Reads an artifact with large payloads retained as reopenable temporary-file sources. Dispose the returned
    /// result when those sources are no longer needed.
    /// </summary>
    private EmailReadResult ReadFileBacked(Stream stream, string? sourceName = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(stream);
        if (!stream.CanRead) throw new ArgumentException("The stream must be readable.", nameof(stream));
        cancellationToken.ThrowIfCancellationRequested();
        var workspace = new EmailReadWorkspace();
        try {
            if (stream.CanSeek) {
                long position = stream.Position;
                try {
                    stream.Position = 0;
                    return ParseStreaming(stream, sourceName, workspace, cancellationToken);
                } finally {
                    stream.Position = position;
                }
            }
            string inputPath = workspace.CreateInputPath();
            CopyInput(stream, inputPath, cancellationToken);
            using (var staged = new FileStream(inputPath, FileMode.Open, FileAccess.Read, FileShare.Read,
                       81920, FileOptions.SequentialScan)) {
                return ParseStreaming(staged, sourceName, workspace, cancellationToken);
            }
        } catch {
            workspace.Dispose();
            throw;
        }
    }

    /// <summary>Reads a file through the streaming payload path.</summary>
    private EmailReadResult ReadFileBacked(string filePath, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(filePath);
        using (var stream = new FileStream(filePath, FileMode.Open, FileAccess.Read, FileShare.Read,
                   81920, FileOptions.SequentialScan)) {
            return ReadFileBacked(stream, filePath, cancellationToken);
        }
    }

    /// <summary>Asynchronously reads an artifact from a file.</summary>
    public async Task<EmailReadResult> ReadDocumentAsync(string path, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(path);
        using (FileStream stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read,
            81920, FileOptions.Asynchronous | FileOptions.SequentialScan)) {
            return await ReadDocumentAsync(stream, path, cancellationToken).ConfigureAwait(false);
        }
    }

    /// <summary>
    /// Asynchronously reads a complete artifact without closing the stream. Seekable streams are read from the
    /// beginning and restored to their original position; non-seekable streams are read forward.
    /// </summary>
    public async Task<EmailReadResult> ReadDocumentAsync(Stream stream, CancellationToken cancellationToken = default) {
        byte[] data = await EmailByteReader.ReadAllAsync(stream, _options.MaxInputBytes, cancellationToken).ConfigureAwait(false);
        return Parse(data, cancellationToken, ownsData: true);
    }

    /// <summary>
    /// Asynchronously reads an artifact without closing the stream and applies extension-defined source semantics.
    /// </summary>
    public async Task<EmailReadResult> ReadDocumentAsync(Stream stream, string? sourceName,
        CancellationToken cancellationToken = default) {
        byte[] data = await EmailByteReader.ReadAllAsync(stream, _options.MaxInputBytes, cancellationToken)
            .ConfigureAwait(false);
        return Parse(data, cancellationToken, ownsData: true, sourceName: sourceName);
    }

    /// <summary>
    /// Asynchronously stages source I/O and reads large payloads into reopenable temporary-file sources. Dispose the
    /// returned result when those sources are no longer needed.
    /// </summary>
    private async Task<EmailReadResult> ReadFileBackedAsync(Stream stream, string? sourceName = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(stream);
        if (!stream.CanRead) throw new ArgumentException("The stream must be readable.", nameof(stream));
        cancellationToken.ThrowIfCancellationRequested();
        var workspace = new EmailReadWorkspace();
        try {
            string inputPath = workspace.CreateInputPath();
            await CopyInputAsync(stream, inputPath, cancellationToken).ConfigureAwait(false);
            using (var staged = new FileStream(inputPath, FileMode.Open, FileAccess.Read, FileShare.Read,
                       81920, FileOptions.SequentialScan)) {
                return await Task.Run(() => ParseStreaming(staged, sourceName, workspace, cancellationToken),
                    cancellationToken).ConfigureAwait(false);
            }
        } catch {
            workspace.Dispose();
            throw;
        }
    }

    /// <summary>Asynchronously reads a file through the streaming payload path.</summary>
    private async Task<EmailReadResult> ReadFileBackedAsync(string filePath,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(filePath);
        using (var stream = new FileStream(filePath, FileMode.Open, FileAccess.Read, FileShare.Read,
                   81920, FileOptions.Asynchronous | FileOptions.SequentialScan)) {
            return await ReadFileBackedAsync(stream, filePath, cancellationToken).ConfigureAwait(false);
        }
    }

    /// <summary>Detects the format in which the data is read as one message.</summary>
    internal static EmailFileFormat DetectMessageFormat(byte[] data, CancellationToken cancellationToken) {
        EmailFileFormat format = DetectFormat(data);
        // Some programs save one message with the separator of the mailbox it came from.
        return format == EmailFileFormat.Mbox && LooksLikeMessage(data) &&
            !MboxFraming.HasSecondMessage(new MemoryStream(data, writable: false), cancellationToken) ? EmailFileFormat.Eml : format;
    }

    /// <summary>Whether a file starts like an MSG, OFT or TNEF file, which hold fields and no internet message.</summary>
    internal static bool HasOutlookSignature(Stream stream) {
        long position = stream.Position;
        try {
            stream.Position = 0;
            var signature = new byte[CompoundSignature.Length];
            int count = 0;
            for (int read; count < signature.Length && (read = stream.Read(signature, count, signature.Length - count)) > 0;) count += read;
            return StartsWith(signature, CompoundSignature) || StartsWith(signature, TnefSignature);
        } finally {
            stream.Position = position;
        }
    }

    /// <summary>Detects the artifact format from content rather than the filename.</summary>
    public static EmailFileFormat DetectFormat(byte[] data) {
        ArgumentNullException.ThrowIfNull(data);
        if (StartsWith(data, CompoundSignature)) {
            return OfficeCompoundFileReader.TryRead(data, out OfficeCompoundFile? compound, out _) &&
                compound != null && compound.Streams.ContainsKey("__properties_version1.0")
                ? EmailFileFormat.OutlookMsg
                : EmailFileFormat.Unknown;
        }
        if (StartsWith(data, TnefSignature)) return EmailFileFormat.Tnef;
        if (StartsWithSeparator(data)) return EmailFileFormat.Mbox;
        return LooksLikeMessage(data) ? EmailFileFormat.Eml : EmailFileFormat.Unknown;
    }

    /// <summary>
    /// Detects an artifact from the beginning of a seekable stream and restores its original position.
    /// Non-seekable streams are inspected forward from their current position.
    /// </summary>
    public static EmailFileFormat DetectFormat(Stream stream, EmailLoadOptions? options = null) {
        ArgumentNullException.ThrowIfNull(stream);
        if (!stream.CanRead) throw new ArgumentException("Stream must be readable.", nameof(stream));
        EmailLoadOptions effectiveOptions = options ?? new EmailLoadOptions();
        if (!stream.CanSeek) {
            return DetectFormat(EmailByteReader.ReadAll(stream, effectiveOptions.MaxInputBytes,
                CancellationToken.None));
        }

        long position = stream.Position;
        try {
            stream.Position = 0;
            long length = stream.Length;
            if (length > effectiveOptions.MaxInputBytes) return EmailFileFormat.Unknown;
            byte[] signature = new byte[(int)Math.Min(8L, length)];
            int read = stream.Read(signature, 0, signature.Length);
            stream.Position = 0;
            if (read == CompoundSignature.Length && StartsWith(signature, CompoundSignature)) {
                bool inspected = OfficeCompoundFileReader.TryContainsStreamPath(stream,
                    "__properties_version1.0", effectiveOptions.MaxInputBytes,
                    effectiveOptions.MaxCompoundDirectoryEntries, out bool contains, out _);
                return inspected && contains ? EmailFileFormat.OutlookMsg : EmailFileFormat.Unknown;
            }

            return DetectFormat(EmailByteReader.ReadAll(stream, effectiveOptions.MaxInputBytes,
                CancellationToken.None));
        } finally {
            stream.Position = position;
        }
    }

    private EmailReadResult Parse(byte[] data, CancellationToken cancellationToken, bool ownsData,
        string? sourceName = null, EmailProcessingBudget? sharedBudget = null, bool countInput = true) {
        cancellationToken.ThrowIfCancellationRequested();
        EmailProcessingBudget budget = sharedBudget ?? new EmailProcessingBudget(_options);
        if (countInput) budget.CountInput(data.LongLength);
        List<EmailDiagnostic> diagnostics = new List<EmailDiagnostic>();
        EmailDocument document;
        if (StartsWith(data, CompoundSignature)) {
            if (!MsgReader.TryRead(data, _options, diagnostics, cancellationToken, out document, budget)) {
                diagnostics.Add(new EmailDiagnostic("EMAIL_FORMAT_UNKNOWN",
                    "The compound artifact is not an Outlook MSG item.", OfficeDiagnosticSeverity.Error));
            }
            cancellationToken.ThrowIfCancellationRequested();
            ApplySourceFormat(document, sourceName);
            if (_options.PreserveRawSource || document.Protection.IsProtected) PreserveRawSource(document, data, ownsData);
            return new EmailReadResult(document, diagnostics.AsReadOnly(), data.LongLength,
                processingBudget: budget.Snapshot());
        }

        EmailFileFormat format = DetectMessageFormat(data, cancellationToken);
        switch (format) {
            case EmailFileFormat.Eml:
                document = MimeParser.Parse(data, _options, diagnostics, cancellationToken, budget);
                break;
            case EmailFileFormat.Tnef:
                // The document refers to the bytes, unless the caller gets them too and could change them.
                bool sharesData = ownsData && !_options.PreserveRawSource;
                document = TnefReader.Read(data, _options, diagnostics, cancellationToken, budget, sharesData);
                if (sharesData) ownsData = false;
                break;
            case EmailFileFormat.Unknown:
                diagnostics.Add(new EmailDiagnostic("EMAIL_FORMAT_UNKNOWN",
                    DescribeOtherFormat(data) ?? "The artifact has no recognized email signature or RFC message header.",
                    OfficeDiagnosticSeverity.Error));
                document = new EmailDocument { Format = EmailFileFormat.Unknown, OutlookItemKind = OutlookItemKind.Unknown };
                break;
            case EmailFileFormat.Mbox:
                diagnostics.Add(new EmailDiagnostic("EMAIL_MBOX_REQUIRES_MAILBOX_READER",
                    "Use EmailMailbox.Load to read all messages from an mbox aggregate.", OfficeDiagnosticSeverity.Error));
                document = new EmailDocument { Format = EmailFileFormat.Mbox, OutlookItemKind = OutlookItemKind.Unknown };
                break;
            case EmailFileFormat.OutlookMsg:
                throw new InvalidOperationException("MSG input must be handled by the compound-file read path.");
            default:
                diagnostics.Add(new EmailDiagnostic("EMAIL_FORMAT_NOT_IMPLEMENTED",
                    string.Concat(format.ToString(), " support is not available in this delivery slice."), OfficeDiagnosticSeverity.Error));
                document = new EmailDocument { Format = format, OutlookItemKind = OutlookItemKind.Unknown };
                break;
        }
        cancellationToken.ThrowIfCancellationRequested();
        if (_options.PreserveRawSource || document.Protection.IsProtected) PreserveRawSource(document, data, ownsData);
        return new EmailReadResult(document, diagnostics.AsReadOnly(), data.LongLength,
            processingBudget: budget.Snapshot());
    }

    private EmailReadResult ParseStreaming(Stream stream, string? sourceName, EmailReadWorkspace workspace,
        CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        if (!stream.CanSeek) throw new ArgumentException("Streaming parsing requires a seekable staged source.", nameof(stream));
        long length = stream.Length - stream.Position;
        var budget = new EmailProcessingBudget(_options);
        budget.CountInput(length);
        if (length > _options.MaxInputBytes) {
            throw EmailLimit.Exceeded(nameof(EmailLoadOptions.MaxInputBytes), length,
                _options.MaxInputBytes);
        }
        byte[] signature = new byte[Math.Min(8, checked((int)length))];
        long start = stream.Position;
        int signatureRead = stream.Read(signature, 0, signature.Length);
        stream.Position = start;
        if (signatureRead == CompoundSignature.Length && StartsWith(signature, CompoundSignature)) {
            var diagnostics = new List<EmailDiagnostic>();
            OfficeCompoundFile? compound = null;
            string? error = null;
            bool read = false;
            try {
                read = OfficeCompoundFileReader.TryReadSelective(stream,
                    EmailCompoundReadPolicy.Create(_options), IsExternalMsgAttachment,
                    workspace.OpenExternalDestination, cancellationToken,
                    out compound, out error);
            } catch (OfficeCompoundStreamLimitExceededException exception) {
                if (EmailCompoundReadPolicy.CreateLimit(exception, _options) is { } limit) throw limit;
            }
            if (!read || compound == null) {
                diagnostics.Add(new EmailDiagnostic("EMAIL_MSG_COMPOUND_INVALID",
                    error ?? "The MSG compound file is invalid.", OfficeDiagnosticSeverity.Error));
                var unknown = new EmailDocument {
                    Format = EmailFileFormat.Unknown,
                    OutlookItemKind = OutlookItemKind.Unknown
                };
                return new EmailReadResult(unknown, diagnostics.AsReadOnly(), length, workspace,
                    budget.Snapshot());
            }

            IReadOnlyDictionary<string, IEmailContentSource> sources = workspace.GetSources();
            if (!MsgReader.TryRead(compound, _options, diagnostics, cancellationToken, sources,
                    out EmailDocument document, budget)) {
                diagnostics.Add(new EmailDiagnostic("EMAIL_FORMAT_UNKNOWN",
                    "The compound artifact is not an Outlook MSG item.", OfficeDiagnosticSeverity.Error));
            }
            ApplySourceFormat(document, sourceName);
            ReportSourceNotRetained(document, diagnostics);
            return new EmailReadResult(document, diagnostics.AsReadOnly(), length, workspace, budget.Snapshot());
        }
        if (signatureRead >= TnefSignature.Length && StartsWith(signature, TnefSignature)) {
            var diagnostics = new List<EmailDiagnostic>();
            EmailDocument document = TnefStreamingParser.Parse(stream, _options, diagnostics,
                cancellationToken, workspace, budget);
            ReportSourceNotRetained(document, diagnostics);
            return new EmailReadResult(document, diagnostics.AsReadOnly(), length, workspace, budget.Snapshot());
        }

        int prefixLength = checked((int)Math.Min(length, 64L * 1024L));
        byte[] prefix = new byte[prefixLength];
        stream.Position = start;
        int prefixRead = 0;
        while (prefixRead < prefix.Length) {
            int read = stream.Read(prefix, prefixRead, prefix.Length - prefixRead);
            if (read == 0) break;
            prefixRead += read;
        }
        stream.Position = start;
        bool isMailbox = StartsWithSeparator(prefix) && MboxFraming.HasSecondMessage(stream, cancellationToken);
        stream.Position = start;
        if (!isMailbox && LooksLikeMessage(prefix)) {
            var diagnostics = new List<EmailDiagnostic>();
            EmailDocument document = MimeStreamingParser.Parse(stream, _options, diagnostics,
                cancellationToken, workspace, budget);
            ReportSourceNotRetained(document, diagnostics);
            return new EmailReadResult(document, diagnostics.AsReadOnly(), length, workspace, budget.Snapshot());
        }

        // Retain the rich bounded parser for unrecognized and aggregate formats so diagnostics remain compatible.
        byte[] data = EmailByteReader.ReadAll(stream, _options.MaxInputBytes, cancellationToken);
        EmailReadResult fallback = Parse(data, cancellationToken, ownsData: true, sourceName: sourceName,
            sharedBudget: budget, countInput: false);
        return new EmailReadResult(fallback.Document, fallback.Diagnostics, fallback.BytesRead, workspace,
            fallback.ProcessingBudget);
    }

    private static bool IsExternalMsgAttachment(string path, long length) =>
        length >= 0 && path.IndexOf("__attach_version1.0_#", StringComparison.OrdinalIgnoreCase) >= 0 &&
        path.EndsWith("/__substg1.0_37010102", StringComparison.OrdinalIgnoreCase);

    private void CopyInput(Stream input, string path, CancellationToken cancellationToken) {
        long originalPosition = input.CanSeek ? input.Position : 0;
        try {
            if (input.CanSeek) input.Position = 0;
            using (var output = new FileStream(path, FileMode.CreateNew, FileAccess.Write, FileShare.Read,
                       81920, FileOptions.SequentialScan)) {
                var buffer = new byte[81920];
                long total = 0;
                while (true) {
                    cancellationToken.ThrowIfCancellationRequested();
                    int read = input.Read(buffer, 0, buffer.Length);
                    if (read == 0) break;
                    total = checked(total + read);
                    if (total > _options.MaxInputBytes) {
                        throw EmailLimit.Exceeded(nameof(EmailLoadOptions.MaxInputBytes), total,
                            _options.MaxInputBytes);
                    }
                    output.Write(buffer, 0, read);
                }
            }
        } finally {
            if (input.CanSeek) input.Position = originalPosition;
        }
    }

    private async Task CopyInputAsync(Stream input, string path, CancellationToken cancellationToken) {
        long originalPosition = input.CanSeek ? input.Position : 0;
        try {
            if (input.CanSeek) input.Position = 0;
            using (var output = new FileStream(path, FileMode.CreateNew, FileAccess.Write, FileShare.Read,
                       81920, FileOptions.Asynchronous | FileOptions.SequentialScan)) {
                var buffer = new byte[81920];
                long total = 0;
                while (true) {
                    int read = await input.ReadAsync(buffer, 0, buffer.Length, cancellationToken).ConfigureAwait(false);
                    if (read == 0) break;
                    total = checked(total + read);
                    if (total > _options.MaxInputBytes) {
                        throw EmailLimit.Exceeded(nameof(EmailLoadOptions.MaxInputBytes), total,
                            _options.MaxInputBytes);
                    }
                    await output.WriteAsync(buffer, 0, read, cancellationToken).ConfigureAwait(false);
                }
                await output.FlushAsync(cancellationToken).ConfigureAwait(false);
            }
        } finally {
            if (input.CanSeek) input.Position = originalPosition;
        }
    }

    private static void ApplySourceFormat(EmailDocument document, string? sourceName) {
        if (document.Format != EmailFileFormat.OutlookMsg || string.IsNullOrWhiteSpace(sourceName)) return;
        string extension;
        try {
            extension = Path.GetExtension(sourceName);
        } catch (Exception exception) when (exception is ArgumentException || exception is NotSupportedException) {
            return;
        }
        if (string.Equals(extension, ".oft", StringComparison.OrdinalIgnoreCase)) {
            document.Format = EmailFileFormat.OutlookTemplate;
        }
    }

    private void ReportSourceNotRetained(EmailDocument document, List<EmailDiagnostic> diagnostics) {
        if (_options.SourceStaysInStore || !_options.PreserveRawSource && !document.Protection.IsProtected) return;
        diagnostics.Add(new EmailDiagnostic("EMAIL_STREAMING_RAW_SOURCE_NOT_RETAINED",
            "The streaming reader retains payloads as reopenable sources and does not duplicate the complete raw artifact in memory.",
            OfficeDiagnosticSeverity.Warning));
    }

    private static void PreserveRawSource(EmailDocument document, byte[] data, bool ownsData) {
        document.RawSource = ownsData ? data : (byte[])data.Clone();
        document.RawSourceModelFingerprint = EmailDocumentStateFingerprint.TryCompute(document);
        if (document.Format == EmailFileFormat.Eml) {
            document.MimeSubjectEditSource = MimeSubjectEditSource.TryCapture(document, document.RawSource);
        }
    }

    private static bool StartsWith(byte[] data, byte[] signature) {
        if (data.Length < signature.Length) return false;
        for (int i = 0; i < signature.Length; i++) {
            if (data[i] != signature[i]) return false;
        }
        return true;
    }

    // "From : name" is a header field with the space that RFC 822 allowed before the colon.
    private static bool StartsWithSeparator(byte[] data) {
        if (!MboxFraming.IsFromLine(data, 0, data.Length)) return false;
        int position = 5;
        while (position < data.Length && (data[position] == ' ' || data[position] == '\t')) position++;
        return position == data.Length || data[position] != ':';
    }

    private static bool LooksLikeMessage(byte[] data) {
        int limit = Math.Min(data.Length, 64 * 1024);
        int lineStart = data.Length >= 3 && data[0] == 0xEF && data[1] == 0xBB && data[2] == 0xBF ? 3 : 0;
        while (lineStart < limit) {
            int lineEnd = lineStart;
            while (lineEnd < limit && data[lineEnd] != '\r' && data[lineEnd] != '\n') lineEnd++;
            if (lineEnd == lineStart) return false;
            for (int i = lineStart; i < lineEnd; i++) {
                // A calendar or contact file begins with a line that otherwise reads as a header.
                if (data[i] == ':' && i > lineStart) return GetContentLineObject(data, lineStart, lineEnd) == null;
                if (IsHeaderNameCharacter(data[i])) continue;
                int colon = i;
                while (colon < lineEnd && (data[colon] == ' ' || data[colon] == '\t')) colon++;
                if (i > lineStart && colon < lineEnd && data[colon] == ':') return true;
                // Mail stores and archives are binary, and a later run of their bytes can read as a header.
                if (Array.IndexOf(data, (byte)0, i, lineEnd - i) >= 0) return false;
                break;
            }
            lineStart = lineEnd + MimeHeaderParser.GetLineEndingLength(data, lineEnd, limit);
        }
        return false;
    }

    private static string? GetContentLineObject(byte[] data, int start, int end) {
        if (end - start > 32) return null;
        string line = Encoding.ASCII.GetString(data, start, end - start).TrimEnd();
        return line.Equals("BEGIN:VCALENDAR", StringComparison.OrdinalIgnoreCase) ? "VCALENDAR"
            : line.Equals("BEGIN:VCARD", StringComparison.OrdinalIgnoreCase) ? "VCARD" : null;
    }

    /// <summary>Names the class that reads the file when it is a calendar, a contact file or a mail store.</summary>
    private static string? DescribeOtherFormat(byte[] data) {
        int start = data.Length >= 3 && data[0] == 0xEF && data[1] == 0xBB && data[2] == 0xBF ? 3 : 0;
        while (start < data.Length && (data[start] == '\r' || data[start] == '\n' || data[start] == ' ' || data[start] == '\t')) start++;
        int end = start;
        while (end < data.Length && end - start <= 32 && data[end] != '\r' && data[end] != '\n') end++;
        switch (GetContentLineObject(data, start, end)) {
            case "VCALENDAR":
                return "This is an iCalendar file, not an email message. Read it with IcsDocument.Load.";
            case "VCARD":
                return "This is a vCard file, not an email message. Read it with VCardDocument.Load and turn its cards into contacts with EmailPortableContentImport.FromVCards.";
        }
        using var stream = new MemoryStream(data, writable: false);
        Store.EmailStoreFormat store = Store.EmailStore.DetectFormat(stream, null, out bool isDbxCatalog);
        if (store != Store.EmailStoreFormat.Unknown || isDbxCatalog) {
            return string.Concat("This is a mail store (", isDbxCatalog ? nameof(Store.EmailStoreFormat.Dbx) : store.ToString(),
                "), not an email message. Open it with EmailStore.Open.");
        }
        return data.Length >= 4 && data[0] == 'P' && data[1] == 'K' && data[2] == 3 && data[3] == 4
            ? "This is a ZIP archive, not an email message. Open an Outlook for Mac archive (.olm) with EmailStore.Open."
            : null;
    }

    private static bool IsHeaderNameCharacter(byte value) {
        return value >= 'a' && value <= 'z' || value >= 'A' && value <= 'Z' ||
            value >= '0' && value <= '9' || value == '!' || value == '#' || value == '$' ||
            value == '%' || value == '&' || value == '\'' || value == '*' || value == '+' ||
            value == '-' || value == '.' || value == '^' || value == '_' || value == '`' ||
            value == '|' || value == '~';
    }
}
