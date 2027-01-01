using System.Text.RegularExpressions;
using OfficeIMO.Email;
using OfficeIMO.Mhtml;

namespace OfficeIMO.Reader.Email;

internal static partial class EmailReaderProjection {
    private static bool IsMailAttachment(EmailAttachment attachment, string name) =>
        attachment.ContentType?.Equals("message/rfc822", StringComparison.OrdinalIgnoreCase) == true ||
        attachment.ContentType?.Equals("message/global", StringComparison.OrdinalIgnoreCase) == true ||
        attachment.ContentType?.Equals("application/vnd.ms-outlook", StringComparison.OrdinalIgnoreCase) == true ||
        attachment.ContentType?.Equals("application/ms-tnef", StringComparison.OrdinalIgnoreCase) == true ||
        attachment.ContentType?.Equals("application/mbox", StringComparison.OrdinalIgnoreCase) == true ||
        TryExtension(name)?.ToLowerInvariant() is ".eml" or ".msg" or ".oft" or ".tnef" or ".emlx" or
            ".mbox" or ".mbx" or ".pst" or ".ost" or ".olm" or ".dbx" or ".nsf";

    private static void AddEmbeddedMessage(EmailAttachment attachment, string attachmentPath,
        Projection parent, ReaderOptions options, EmailDocumentProjectionCursor cursor, int depth,
        CancellationToken cancellationToken) {
        OfficeDocumentReadResult child;
        Projection projection;
        using (ReaderReadScope.Enter(options, nested: true)) {
            ReaderNestedContent.ReserveDecodedInput(attachment.Content?.LongLength ?? Math.Max(0, attachment.Length));
            var document = attachment.EmbeddedDocument!;
            projection = new Projection(attachmentPath, document.Format) {
                MessageOptions = parent.MessageOptions,
                ConcealedTextPolicy = parent.ConcealedTextPolicy,
                Parts = parent.Parts
            };
            projection.Documents.Add(document);
            projection.MailboxEntries.Add(null);
            AddDocument(document, null, attachmentPath, projection, options, cursor, depth, cancellationToken);
            var source = new ReaderSource {
                Path = attachmentPath,
                SourceId = ReaderSource.IdForKey(attachmentPath),
                SourceHash = options.ComputeHashes && attachment.Content != null ? OfficeDocumentAssetHash.ComputeSha256Hex(attachment.Content) : null,
                Length = attachment.Content?.LongLength ?? attachment.Length
            };
            EnrichChunks(projection.Chunks, source, options.ComputeHashes);
            child = ReaderReadScope.Complete(CreateResult(projection, attachmentPath, source.ToDocumentSource()));
        }
        ReaderReadScope.RecordNested(attachmentPath, child);
        foreach (var chunk in child.Chunks) {
            var flattened = chunk.CopyForContainer();
            ClearNestedSource(flattened);
            parent.Chunks.Add(flattened);
        }
        parent.Assets.AddRange(projection.Assets);
        parent.Diagnostics.AddRange(projection.Diagnostics);
        parent.AttachmentAttempted += projection.AttachmentAttempted;
        parent.AttachmentSucceeded += projection.AttachmentSucceeded;
        parent.AttachmentSkipped += projection.AttachmentSkipped;
        parent.AttachmentEmpty += projection.AttachmentEmpty;
        parent.AttachmentFailed += projection.AttachmentFailed;
        parent.EmbeddedAttachmentCount += projection.EmbeddedAttachmentCount;
    }

    private static void AddAttachmentContent(
        EmailAttachment attachment, string fileName, string attachmentPath, string subject,
        ReaderChunk attachmentChunk, Projection projection, ReaderOptions options,
        EmailDocumentProjectionCursor cursor, CancellationToken cancellationToken) {
        string sourceName = ReaderMediaTypes.ResolveSourceName(fileName, attachment.ContentType);
        bool hasHandler = ReaderNestedContent.CanRead(sourceName);
        bool plainText = IsPlainTextAttachment(sourceName, attachment.ContentType);
        ReaderInputKind kind = DocumentReaderEngine.DetectKind(sourceName);
        bool declaredHtml = IsHtmlContentType(attachment.ContentType);
        bool declaredText = declaredHtml || attachment.ContentType?.StartsWith("text/", StringComparison.OrdinalIgnoreCase) == true;
        bool binary = false;
        // The content decides when the name says nothing, when the caller prefers it, and when the declared type contradicts the name.
        // Web pages are often named like an Office file, and their concealed text has to be found.
        bool inspect = hasHandler
            ? options.DetectionMode == ReaderDetectionMode.PreferContent ||
              kind is ReaderInputKind.Word or ReaderInputKind.Excel or ReaderInputKind.PowerPoint || declaredText && (kind == ReaderInputKind.Unknown || IsDocumentKind(kind))
            : !plainText && !NamesFormat(sourceName);
        if (inspect && HasPayload(attachment)) {
            Stream? content = null;
            try {
                content = OpenSeekable(attachment, sourceName, options, cancellationToken);
                bool recognized = ReaderNestedContent.CanReadContent(content, sourceName, options, cancellationToken, out kind);
                hasHandler |= recognized;
                binary = kind == ReaderInputKind.Pdf ||
                    (IsDocumentKind(kind) || kind == ReaderInputKind.Unknown && recognized) && !ReaderNestedContent.IsText(content);
            } catch (Exception exception) when (exception is not OperationCanceledException &&
                (content == null || !ReaderLimit.IsTerminal(exception, includeAdmission: false))) {
                // A payload too large to look into only costs this attachment, as nothing asked for it by its format yet.
                projection.AttachmentAttempted++;
                AttachmentFailure(projection, attachmentChunk, attachmentPath, exception);
                return;
            } finally {
                content?.Dispose();
            }
            if (hasHandler && kind == ReaderInputKind.Email && !projection.IncludeEmbeddedMessageContent) {
                projection.AttachmentSkipped++;
                AttachmentOutcome(projection, attachmentChunk, attachmentPath, "EMAIL_ATTACHMENT_READER_EMBEDDED_CONTENT_OMITTED",
                    "Embedded mail content was excluded by the parent-only policy.", includeChunkWarning: false);
                return;
            }
        }
        if (!hasHandler && !plainText) {
            projection.AttachmentSkipped++;
            AttachmentOutcome(projection, attachmentChunk, attachmentPath, "EMAIL_ATTACHMENT_READER_UNSUPPORTED",
                "No registered Reader handler or plain-text fallback supports this attachment.");
            return;
        }
        if (!HasPayload(attachment)) {
            projection.AttachmentSkipped++;
            AttachmentOutcome(projection, attachmentChunk, attachmentPath, "EMAIL_ATTACHMENT_READER_CONTENT_UNAVAILABLE",
                "The attachment has no available payload to extract.");
            return;
        }

        projection.AttachmentAttempted++;
        try {
            bool rtf = string.Equals(TryExtension(sourceName), ".rtf", StringComparison.OrdinalIgnoreCase) ||
                string.Equals(attachment.ContentType, "text/rtf", StringComparison.OrdinalIgnoreCase) ||
                string.Equals(attachment.ContentType, "application/rtf", StringComparison.OrdinalIgnoreCase);
            bool archive = TryExtension(sourceName)?.ToLowerInvariant() is ".mht" or ".mhtml";
            bool filter = projection.ConcealedTextPolicy != EmailConcealedTextPolicy.Preserve;
            bool filterArchive = filter && archive;
            // The declared type counts too, so a page named .txt does not pass its concealed text on.
            bool filterHtml = filter && !archive && !(binary && hasHandler) && (kind == ReaderInputKind.Html || declaredHtml);
            bool text = filterHtml || !filterArchive && !rtf && !(binary && hasHandler) && (plainText || declaredText);
            EmailAttachmentTextResult? decoded = text
                ? attachment.ReadText(options.MaxInputBytes ?? 16L * 1024L * 1024L, cancellationToken)
                : null;
            if (decoded != null) {
                foreach (EmailDiagnostic diagnostic in decoded.Diagnostics) {
                    projection.Diagnostics.Add(new EmailDiagnostic(diagnostic.Code, diagnostic.Message, diagnostic.Severity, attachmentPath));
                }
                string[] warnings = decoded.Diagnostics.Select(item => item.Code + ": " + item.Message).ToArray();
                if (warnings.Length > 0)
                    attachmentChunk.Warnings = (attachmentChunk.Warnings ?? Array.Empty<string>()).Concat(warnings).ToArray();
            }
            string? decodedText = decoded?.Text;
            // Data that is only declared as HTML keeps its own format.
            if (filterHtml && kind != ReaderInputKind.Html && !HtmlMarkup.IsMatch(decodedText!)) filterHtml = false;
            if (filterHtml) decodedText = WithoutConcealedText(decodedText!, attachmentPath, projection);
            // Filtering drops the root element, so neither the content nor another extension leads to the HTML handler any more.
            string readName = filterHtml && hasHandler && DocumentReaderEngine.DetectKind(sourceName) != ReaderInputKind.Html &&
                ReaderNestedContent.CanRead(sourceName + ".html") ? sourceName + ".html" : sourceName;
            using Stream stream = filterArchive
                ? WithoutConcealedArchiveText(attachment, attachmentPath, projection, options, cancellationToken)
                : decodedText != null
                ? new MemoryStream(EncodeAttachmentProjection(decodedText, readName), writable: false)
                : attachment.OpenContentStream();
            IReadOnlyList<ReaderChunk> nested;
            if (hasHandler) {
                // The chunks get a position in the message, so they have to be in reading order.
                nested = OfficeDocumentModelTraversal.OrderChunks(
                    ReaderNestedContent.ReadDocumentInContainer(stream, readName, attachmentPath, CloneWithoutHashes(options), cancellationToken));
            } else {
                using (ReaderReadScope.Enter(options, nested: true)) {
                    ReaderNestedContent.ReserveDecodedInput(Encoding.UTF8.GetByteCount(decodedText!));
                    nested = BuildPlainAttachmentChunks(decodedText!, options.MaxChars);
                }
            }

            for (int index = 0; index < nested.Count; index++) {
                ReaderChunk child = nested[index].CopyForContainer(attachmentPath, readName);
                int blockIndex = cursor.NextBlockIndex++;
                child.Id = $"email:attachment-content:{blockIndex.ToString("D6", CultureInfo.InvariantCulture)}:{index.ToString("D4", CultureInfo.InvariantCulture)}";
                child.Location = CloneNestedLocation(child.Location, child.Location.Path!,
                    subject + " > Attachment: " + fileName, blockIndex, child.Location.SourceBlockKind);
                ClearNestedSource(child);
                projection.Chunks.Add(child);
            }
            if (!nested.Any(chunk => !string.IsNullOrWhiteSpace(chunk.Text) || !string.IsNullOrWhiteSpace(chunk.Markdown))) {
                projection.AttachmentEmpty++;
                AttachmentOutcome(projection, attachmentChunk, attachmentPath, "EMAIL_ATTACHMENT_READER_EMPTY",
                    "Extraction completed without readable text.");
            } else {
                projection.AttachmentSucceeded++;
                AttachmentOutcome(projection, attachmentChunk, attachmentPath, "EMAIL_ATTACHMENT_READER_SUCCEEDED",
                    "Extraction produced readable attachment content.", includeChunkWarning: false);
            }
        } catch (OperationCanceledException) {
            throw;
        } catch (Exception exception) when (!ReaderLimit.IsTerminal(exception, includeAdmission: false)) {
            AttachmentFailure(projection, attachmentChunk, attachmentPath, exception);
        }
    }

    private const string AttachmentFailedCode = "EMAIL_ATTACHMENT_READER_FAILED";

    private static void AttachmentFailure(Projection projection, ReaderChunk attachmentChunk, string attachmentPath, Exception exception) {
        projection.AttachmentFailed++;
        AttachmentOutcome(projection, attachmentChunk, attachmentPath, AttachmentFailedCode,
            (exception as OfficeLimitExceededException ?? exception.InnerException as OfficeLimitExceededException) is { } limit
                ? "The attachment exceeds a read limit: " + ReaderLimit.Describe(limit)
                : exception.GetType().Name + " while extracting the attachment.", OfficeDiagnosticSeverity.Warning);
    }

    private static readonly Regex HtmlMarkup = new("<(?:!|/?[A-Za-z][A-Za-z0-9:-]*(?:[\\s/>]|$))", RegexOptions.CultureInvariant | RegexOptions.Compiled);

    /// <summary>Formats that are normally binary, so their bytes must not be decoded as text because of a declared type.</summary>
    private static bool IsDocumentKind(ReaderInputKind kind) => kind is ReaderInputKind.Word or ReaderInputKind.Excel or ReaderInputKind.PowerPoint or
        ReaderInputKind.Pdf or ReaderInputKind.Zip or ReaderInputKind.Epub or ReaderInputKind.Visio or ReaderInputKind.OpenDocument or
        ReaderInputKind.OneNote or ReaderInputKind.IWork or ReaderInputKind.Xps or ReaderInputKind.Chm or ReaderInputKind.DjVu or ReaderInputKind.Dbf or
        ReaderInputKind.Publisher or ReaderInputKind.Mobi or ReaderInputKind.Comic or ReaderInputKind.Access or ReaderInputKind.Project;

    private static bool IsHtmlContentType(string? contentType) =>
        string.Equals(contentType, "text/html", StringComparison.OrdinalIgnoreCase) ||
        string.Equals(contentType, "application/xhtml+xml", StringComparison.OrdinalIgnoreCase);

    /// <summary>Applies the policy to the page inside a web archive and keeps its other parts.</summary>
    private static MemoryStream WithoutConcealedArchiveText(EmailAttachment attachment, string attachmentPath, Projection projection,
        ReaderOptions options, CancellationToken cancellationToken) {
        using Stream source = attachment.OpenContentStream();
        using MhtmlDocument archive = MhtmlDocument.Load(source, new MhtmlLoadOptions {
            MimeOptions = new EmailLoadOptions { MaxInputBytes = options.MaxInputBytes ?? OfficeDocumentReaderBuilderMhtmlExtensions.DefaultMaxInputBytes }
        }, cancellationToken: cancellationToken);
        using MhtmlDocument filtered = MhtmlDocument.Create(WithoutConcealedText(archive.Html, attachmentPath, projection), new MhtmlCreateOptions {
            Resources = archive.Resources, ContentLocation = archive.ContentLocation, RootContentId = archive.RootContentId, Subject = archive.Subject
        });
        return new MemoryStream(filtered.ToBytes(cancellationToken: cancellationToken), writable: false);
    }

    /// <summary>Applies the policy of the message body to an HTML attachment and reports what it found there.</summary>
    private static string WithoutConcealedText(string html, string attachmentPath, Projection projection) {
        var document = EmailDocument.Create();
        document.Body.Html = html;
        EmailBodyProjectionResult result = document.ProjectBody(new EmailBodyProjectionOptions {
            IncludeResources = false,
            SelectionPolicy = EmailBodySelectionPolicy.Richest,
            RemoteResourcePolicy = EmailRemoteResourcePolicy.Block,
            InspectContentSafety = true,
            ConcealedTextPolicy = projection.ConcealedTextPolicy
        });
        foreach (EmailDiagnostic diagnostic in result.Diagnostics)
            projection.Diagnostics.Add(new EmailDiagnostic(diagnostic.Code, diagnostic.Message, diagnostic.Severity, attachmentPath));
        return result.Html ?? string.Empty;
    }

    private static bool HasPayload(EmailAttachment attachment) =>
        attachment.Content is { Length: > 0 } || attachment.ContentSource != null;

    /// <summary>False for a missing extension and for the generic ones mail software gives to undeclared binary content.</summary>
    private static bool NamesFormat(string sourceName) =>
        TryExtension(sourceName)?.ToLowerInvariant() is not (null or ".bin" or ".dat");

    /// <summary>Opens the payload for recognition. Mailbox stores stream theirs forward only, so it is buffered within the read limits.</summary>
    private static Stream OpenSeekable(EmailAttachment attachment, string sourceName, ReaderOptions options, CancellationToken cancellationToken) {
        Stream stream = attachment.OpenContentStream();
        if (stream.CanSeek) return stream;
        using (stream) return ReaderNestedContent.Buffer(stream, sourceName, options, cancellationToken);
    }

    private static void AttachmentOutcome(Projection projection, ReaderChunk chunk, string path,
        string code, string message, OfficeDiagnosticSeverity severity = OfficeDiagnosticSeverity.Information,
        bool includeChunkWarning = true) {
        projection.Diagnostics.Add(new EmailDiagnostic(code, message, severity, path));
        if (includeChunkWarning)
            chunk.Warnings = (chunk.Warnings ?? Array.Empty<string>()).Concat(new[] { code + ": " + message }).ToArray();
    }
}
