namespace OfficeIMO.Email.Store;

/// <summary>Turns one mail note into the shared message model.</summary>
internal sealed class NsfMessageReader {
    private const string BodyField = "Body";
    private const long MaximumMemoryMessageLength = 16L * 1024 * 1024;

    // These documents have senders or participants as well, but they are not messages.
    private static readonly HashSet<string> OtherForms = new HashSet<string>(StringComparer.OrdinalIgnoreCase) {
        "Appointment", "Task", "Person", "Group"
    };
    private static readonly HashSet<string> MailForms = new HashSet<string>(StringComparer.OrdinalIgnoreCase) {
        "Memo", "Reply", "Reply With History", "NonDelivery Report", "Delivery Report", "Return Receipt", "Phone Message"
    };

    private readonly NsfDatabase _database;
    private readonly EmailStoreReaderOptions _options;
    private readonly string _location;
    private readonly Action<EmailStoreDiagnostic> _report;
    private readonly CancellationToken _cancellationToken;
    private int _unavailableParts;

    internal NsfMessageReader(NsfDatabase database, EmailStoreReaderOptions options, string location,
        Action<EmailStoreDiagnostic> report, CancellationToken cancellationToken) {
        _database = database;
        _options = options;
        _location = location;
        _report = report;
        _cancellationToken = cancellationToken;
    }

    /// <summary>Decides from the item table and a few short fields whether a document is a message.</summary>
    internal static bool IsMail(NsfNote note, CancellationToken cancellationToken) {
        note.LoadItems(cancellationToken);
        if (note.IsHidden || note.Items.Any(item => item.Is("$Name"))) return false;
        if (note.Items.Any(item => item.Is(BodyField) && item.Field.Type == NsfItemType.MimePart)) return true;
        string form = new NsfFields(note, int.MaxValue, cancellationToken).Text("Form") ?? string.Empty;
        if (MailForms.Contains(form)) return true;
        return !OtherForms.Contains(form) && note.Items.Any(item => item.Is("From")) &&
            note.Items.Any(item => item.Is("SendTo") || item.Is("PostedDate") || item.Is("DeliveredDate"));
    }

    internal EmailStoreItemSummary ReadSummary(NsfNote note) {
        var fields = CreateFields(note, _options.MaxDecodedPropertyBytesPerItem);
        List<NsfValue> parts = ReadMimeParts(note, fields);
        var document = new EmailDocument { MessageClass = "IPM.Note" };
        if (parts.Count > 0) {
            using var headers = new MemoryStream();
            var writer = new NsfMimeWriter(fields, Array.Empty<NsfAttachment>(), headers, _options.MaxMessageBytes, _cancellationToken);
            writer.WriteHeaders(note);
            writer.WriteParts(parts, headersOnly: true);
            headers.Position = 0;
            var diagnostics = new List<EmailDiagnostic>();
            try {
                document = MimeHeaderParser.ReadEnvelope(headers, EmailStoreMessageReader.CreateOptions(_options),
                    diagnostics, _cancellationToken);
            } catch (OfficeLimitExceededException exception) when (exception.Owner == OfficeLimitOwners.Email) {
                throw EmailStoreMessageReader.ConvertLimit(exception);
            }
            CopyDiagnostics(diagnostics);
        }
        ApplyFields(document, note, fields);
        bool hasAttachments = ReadAttachments(fields).Any(attachment => !attachment.IsMessageText);
        return new EmailStoreItemSummary(document, hasAttachments, isRead: null, isHeaderOnly: false);
    }

    internal EmailStoreItem ReadItem(NsfNote note, string itemId, string folderId, EmailStoreItemReadOptions options,
        EmailStoreReadResources resources) {
        long maximumDecodedBytes = Math.Min(options.MaxDecodedPropertyBytes ?? _options.MaxDecodedPropertyBytesPerItem,
            _options.MaxDecodedPropertyBytesPerItem);
        bool includeAttachments = options.Includes(EmailStoreItemReadParts.AttachmentContent);
        bool includeEmbedded = options.Includes(EmailStoreItemReadParts.EmbeddedItems);
        var fields = CreateFields(note, maximumDecodedBytes);
        List<NsfAttachment> attachments = ReadAttachments(fields);
        List<NsfValue> parts = ReadMimeParts(note, fields);

        EmailReadResult? result = null;
        try {
            if (parts.Count > 0) {
                result = ReadMimeMessage(note, fields, parts, attachments, options, maximumDecodedBytes);
            } else {
                result = new EmailReadResult(new EmailDocument { Format = EmailFileFormat.Unknown }, Array.Empty<EmailDiagnostic>(), 0);
                ReadRichText(result.Document, note, fields, maximumDecodedBytes);
            }
            EmailDocument document = result.Document;
            resources.Adopt(result);
            ApplyFields(document, note, fields);
            AddAttachments(document, attachments, includeAttachments, options.PreferStreamingAttachmentContent, resources);
            ReportNoteState(note, fields);

            document.Properties["EmailStore:Format"] = EmailStoreFormat.Nsf.ToString();
            document.Properties["EmailStore:FolderId"] = folderId;
            document.Properties["EmailStore:ItemId"] = itemId;
            if (_unavailableParts > 0) document.Properties["Nsf:UnavailablePartCount"] = _unavailableParts;

            EmailStoreItemReadParts loaded = EmailStoreItemReadParts.All;
            if (!includeAttachments) loaded &= ~EmailStoreItemReadParts.AttachmentContent;
            if (!includeEmbedded) loaded &= ~EmailStoreItemReadParts.EmbeddedItems;
            return new EmailStoreItem(itemId, folderId, document, loadedParts: loaded, format: EmailStoreFormat.Nsf);
        } finally {
            result?.Dispose();
        }
    }

    private void AddAttachments(EmailDocument document, List<NsfAttachment> attachments, bool includeContent, bool prefersFiles,
        EmailStoreReadResources resources) {
        if (!includeContent || !prefersFiles || attachments.Count == 0) {
            foreach (NsfAttachment attachment in attachments) document.AttachmentList.Add(CreateAttachment(attachment, includeContent, null));
            return;
        }
        var workspace = new EmailReadWorkspace();
        // The session keeps the files. Until it does, disposing the result deletes them.
        using var stored = new EmailReadResult(new EmailDocument(), Array.Empty<EmailDiagnostic>(), 0, workspace);
        foreach (NsfAttachment attachment in attachments) stored.Document.AttachmentList.Add(CreateAttachment(attachment, true, workspace));
        document.AttachmentList.AddRange(stored.Document.AttachmentList);
        resources.Adopt(stored);
    }

    private NsfFields CreateFields(NsfNote note, long maximumDecodedBytes) {
        note.LoadItems(_cancellationToken);
        if (note.Items.Count > _options.MaxPropertiesPerItem) {
            throw EmailStoreLimit.Exceeded(nameof(EmailStoreReaderOptions.MaxPropertiesPerItem),
                note.Items.Count, _options.MaxPropertiesPerItem);
        }
        return new NsfFields(note, maximumDecodedBytes, _cancellationToken);
    }

    private static List<NsfValue> ReadMimeParts(NsfNote note, NsfFields fields) {
        var parts = new List<NsfValue>();
        foreach (NsfNote.NsfItemEntry item in note.Items) {
            if (!item.Is(BodyField) || item.IsEncrypted) continue;
            NsfValue value = fields.Read(item);
            if (value.Type == NsfItemType.MimePart) parts.Add(value);
        }
        return parts;
    }

    private List<NsfAttachment> ReadAttachments(NsfFields fields) {
        var attachments = new List<NsfAttachment>();
        foreach (NsfNote.NsfItemEntry item in fields.Named("$FILE")) {
            NsfAttachment? attachment = NsfAttachment.Read(_database, fields.Read(item), item.IsEncrypted);
            if (attachment == null) continue;
            attachments.Add(attachment);
            if (attachments.Count > _options.MaxAttachmentsPerItem) {
                throw EmailStoreLimit.Exceeded(nameof(EmailStoreReaderOptions.MaxAttachmentsPerItem),
                    attachments.Count, _options.MaxAttachmentsPerItem);
            }
        }
        long total = 0;
        foreach (NsfAttachment attachment in attachments) {
            if (attachment.Length > _options.MaxAttachmentBytes) {
                throw EmailStoreLimit.Exceeded(nameof(EmailStoreReaderOptions.MaxAttachmentBytes),
                    attachment.Length, _options.MaxAttachmentBytes);
            }
            total += attachment.Length;
        }
        if (total > _options.MaxTotalAttachmentBytes) {
            throw EmailStoreLimit.Exceeded(nameof(EmailStoreReaderOptions.MaxTotalAttachmentBytes),
                total, _options.MaxTotalAttachmentBytes);
        }
        return attachments;
    }

    private EmailReadResult ReadMimeMessage(NsfNote note, NsfFields fields, List<NsfValue> parts,
        List<NsfAttachment> attachments, EmailStoreItemReadOptions options, long maximumDecodedBytes) {
        using var workspace = new MessageWorkspace(note.NonSummaryLength + attachments.Sum(attachment => attachment.Length * 3 / 2));
        var writer = new NsfMimeWriter(fields, attachments, workspace.Stream, _options.MaxMessageBytes, _cancellationToken);
        writer.WriteHeaders(note);
        writer.WriteParts(parts, headersOnly: false);
        workspace.Stream.Position = 0;
        EmailReadResult result = EmailStoreMessageReader.Read(workspace.Stream, _options, _cancellationToken,
            options.Includes(EmailStoreItemReadParts.AttachmentContent), maximumDecodedBytes,
            options.Includes(EmailStoreItemReadParts.EmbeddedItems), options.PreferStreamingAttachmentContent);
        try {
            if (result.Document.Format != EmailFileFormat.Eml) throw NsfSource.Invalid("The stored message is not an RFC message.");
            attachments.RemoveAll(writer.UsedAttachments.Contains);
            foreach (string reason in writer.UnavailableParts) ReportUnavailable(reason);
            CopyDiagnostics(result.Diagnostics);
            return result;
        } catch {
            result.Dispose();
            throw;
        }
    }

    private void ReadRichText(EmailDocument document, NsfNote note, NsfFields fields, long maximumDecodedBytes) {
        bool isEncrypted = note.Items.Any(item => item.IsEncrypted && item.Is(BodyField) || item.Is("$SealData"));
        if (isEncrypted) {
            _unavailableParts++;
            _report(new EmailStoreDiagnostic("EMAIL_STORE_NSF_MESSAGE_ENCRYPTED",
                "The message body is encrypted for its recipients and is not available without the Notes ID file.",
                OfficeDiagnosticSeverity.Warning, _location, "read-item", null, null, null, null,
                EmailDiagnosticDisposition.Skipped, EmailDataLossRisk.Confirmed,
                "Open the message in Notes with the recipient's ID and save it without encryption."));
        }

        var body = new NsfRichText(maximumDecodedBytes);
        bool hasRichText = false;
        foreach (NsfNote.NsfItemEntry item in fields.Named(BodyField)) {
            if (item.IsEncrypted || item.IsPlaceholder) continue;
            NsfValue value = fields.Read(item);
            if (value.Type != NsfItemType.Composite) continue;
            body.Append(value, _cancellationToken);
            hasRichText = true;
        }
        if (!hasRichText) {
            List<string> text = fields.Texts(BodyField);
            if (text.Count > 0) document.Body.Text = string.Join("\r\n", text).Replace("\r\n", "\n").Replace("\n", "\r\n");
            return;
        }

        document.Body.Text = body.GetText();
        document.Body.Html = body.GetHtml();
        foreach (NsfRichTextImage image in body.Images) {
            document.AttachmentList.Add(new EmailAttachment {
                FileName = image.FileName,
                ContentType = image.ContentType,
                ContentId = image.ContentId,
                IsInline = true,
                IsMimeRelated = true,
                Length = image.Content.Length,
                Content = image.Content
            });
        }
        string left = body.HasDocumentLinks ? "Links to other Notes documents and some formatting were left out."
            : "Some formatting was left out.";
        _report(new EmailStoreDiagnostic("EMAIL_STORE_NSF_RICH_TEXT_SIMPLIFIED",
            "The Notes rich text was converted to plain text and basic HTML. " + left,
            OfficeDiagnosticSeverity.Information, _location));
        if (body.HasUnknownCharacters) ReportUnknownCharacters();
        if (body.IsDamaged) {
            _unavailableParts++;
            _report(new EmailStoreDiagnostic("EMAIL_STORE_NSF_RICH_TEXT_DAMAGED",
                "A part of the rich text has an invalid structure and was left out.", OfficeDiagnosticSeverity.Warning,
                _location, "read-item", null, null, null, null, EmailDiagnosticDisposition.Skipped,
                EmailDataLossRisk.Confirmed, null));
        }
    }

    private EmailAttachment CreateAttachment(NsfAttachment source, bool includeContent, EmailReadWorkspace? workspace) {
        var attachment = new EmailAttachment {
            FileName = source.Name,
            Length = source.Length,
            CreatedDate = source.Created,
            ModifiedDate = source.Modified,
            IsHidden = source.IsMessageText
        };
        if (!includeContent) return attachment;
        string? failure;
        if (workspace != null) {
            string path = workspace.CreateContentPath();
            using (var output = new FileStream(path, FileMode.CreateNew, FileAccess.Write, FileShare.None))
                failure = source.CopyTo(output, _cancellationToken);
            if (failure == null) {
                attachment.ContentSource = workspace.RegisterContent(path, path, source.Length);
            } else {
                File.Delete(path);
            }
        } else {
            using var output = new MemoryStream();
            failure = source.CopyTo(output, _cancellationToken);
            if (failure == null) attachment.Content = output.ToArray();
        }
        if (failure != null) ReportUnavailable("The file " + source.Name + " " + failure + ".");
        return attachment;
    }

    /// <summary>Fills what the internet header fields did not provide from the fields of the note.</summary>
    private void ApplyFields(EmailDocument document, NsfNote note, NsfFields fields) {
        document.OutlookItemKind = OutlookItemKind.Message;
        document.MessageClass ??= "IPM.Note";
        document.Subject ??= fields.Text("Subject");
        document.MessageId ??= fields.Text("$MessageID");
        document.Date ??= fields.Time("PostedDate");
        document.ReceivedDate ??= fields.Time("DeliveredDate");
        if (document.From == null) {
            EmailAddress? author = Addresses(fields, "From", "INetFrom").FirstOrDefault();
            EmailAddress? principal = Addresses(fields, "Principal", "INetPrincipal").FirstOrDefault();
            document.From = principal ?? author;
            if (principal != null && author != null && !string.Equals(principal.RawValue, author.RawValue, StringComparison.OrdinalIgnoreCase))
                document.Sender ??= author;
        }
        if (document.RecipientList.Count == 0) {
            AddRecipients(document, fields, "SendTo", "INetSendTo", EmailRecipientKind.To);
            AddRecipients(document, fields, "CopyTo", "INetCopyTo", EmailRecipientKind.Cc);
            AddRecipients(document, fields, "BlindCopyTo", "INetBlindCopyTo", EmailRecipientKind.Bcc);
            AddRecipients(document, fields, "ReplyTo", "INetReplyTo", EmailRecipientKind.ReplyTo);
        }

        EmailMessageMetadata metadata = document.MessageMetadata;
        metadata.CreatedDate ??= fields.Time("$Created");
        metadata.ModifiedDate ??= note.Modified;
        metadata.InReplyToId ??= fields.Text("In_Reply_To");
        metadata.InternetReferences ??= fields.Text("References");
        metadata.Importance ??= fields.Text("Importance") switch {
            "1" => EmailMessageImportance.High,
            "2" => EmailMessageImportance.Normal,
            "3" => EmailMessageImportance.Low,
            _ => null
        };
        // Drafts have neither been sent nor delivered.
        metadata.IsDraft = !fields.Has("PostedDate") && !fields.Has("DeliveredDate");
        foreach (string category in fields.Texts("Categories")) {
            if (!string.IsNullOrWhiteSpace(category) && !metadata.Categories.Contains(category, StringComparer.OrdinalIgnoreCase))
                metadata.Categories.Add(category);
        }
        if (fields.HasUnknownCharacters) ReportUnknownCharacters();
    }

    private static void AddRecipients(EmailDocument document, NsfFields fields, string name, string internetName,
        EmailRecipientKind kind) {
        foreach (EmailAddress address in Addresses(fields, name, internetName))
            document.RecipientList.Add(new EmailRecipient(kind, address));
    }

    /// <summary>Reads Notes names and adds the internet addresses when the message has one for each name.</summary>
    private static IEnumerable<EmailAddress> Addresses(NsfFields fields, string name, string internetName) {
        List<string> values = fields.Texts(name).Where(value => !string.IsNullOrWhiteSpace(value)).ToList();
        List<string> internet = fields.Texts(internetName);
        for (int index = 0; index < values.Count; index++) {
            string value = values[index].Trim();
            string? address = internet.Count == values.Count ? internet[index].Trim() : null;
            yield return CreateAddress(value, address);
        }
    }

    internal static EmailAddress CreateAddress(string value, string? internetAddress) {
        EmailAddress? internet = internetAddress != null && internetAddress.IndexOf('@') > 0
            ? MimeAddressParser.ParseMany(internetAddress).FirstOrDefault() : null;
        if (!IsNotesName(value)) {
            EmailAddress? parsed = value.IndexOf('@') > 0 ? MimeAddressParser.ParseMany(value).FirstOrDefault() : null;
            if (parsed?.Address != null) return parsed;
        }
        // A Notes name is no internet address. Without one from the message only the name is known.
        return new EmailAddress(internet?.Address, Abbreviate(value), value);
    }

    private static bool IsNotesName(string value) {
        int separator = value.IndexOf('/');
        int at = value.IndexOf('@');
        return value.StartsWith("CN=", StringComparison.OrdinalIgnoreCase) ||
            separator > 0 && value.IndexOf('<') < 0 && (at < 0 || separator < at);
    }

    /// <summary>Shortens <c>CN=Jane Doe/O=Example</c> to <c>Jane Doe/Example</c>, as Notes shows it.</summary>
    private static string Abbreviate(string value) {
        if (!value.StartsWith("CN=", StringComparison.OrdinalIgnoreCase)) return value;
        string[] components = value.Split('/');
        for (int index = 0; index < components.Length; index++) {
            int equals = components[index].IndexOf('=');
            if (equals > 0 && equals <= 2) components[index] = components[index].Substring(equals + 1);
        }
        return string.Join("/", components);
    }

    private void ReportNoteState(NsfNote note, NsfFields fields) {
        if (!note.IsTruncated && !fields.Has("$DocBytesTruncated")) return;
        _unavailableParts++;
        _report(new EmailStoreDiagnostic("EMAIL_STORE_NSF_MESSAGE_TRUNCATED",
            "Notes replicated only a part of this message. Attachments or a part of the body are missing in the database.",
            OfficeDiagnosticSeverity.Warning, _location, "read-item", null, null, null, null,
            EmailDiagnosticDisposition.Observed, EmailDataLossRisk.Confirmed,
            "Replicate the complete message in Notes and read the database again."));
    }

    private void ReportUnavailable(string reason) {
        _unavailableParts++;
        _report(new EmailStoreDiagnostic("EMAIL_STORE_NSF_CONTENT_UNAVAILABLE", reason, OfficeDiagnosticSeverity.Warning,
            _location, "read-item", null, null, null, null, EmailDiagnosticDisposition.Skipped,
            EmailDataLossRisk.Confirmed, null));
    }

    private void ReportUnknownCharacters() => _report(new EmailStoreDiagnostic("EMAIL_STORE_NSF_TEXT_UNMAPPED",
        "Some characters have no known mapping and were replaced.", OfficeDiagnosticSeverity.Warning, _location,
        "read-item", null, null, null, null, EmailDiagnosticDisposition.Recovered, EmailDataLossRisk.Confirmed, null));

    private void CopyDiagnostics(IEnumerable<EmailDiagnostic> diagnostics) {
        foreach (EmailDiagnostic diagnostic in diagnostics) {
            string location = diagnostic.Location == null ? _location : _location + "/" + diagnostic.Location;
            _report(new EmailStoreDiagnostic(diagnostic.Code, diagnostic.Message, diagnostic.Severity, location,
                diagnostic.Operation, diagnostic.ByteOffset, diagnostic.LimitName, diagnostic.ActualValue,
                diagnostic.MaximumValue, diagnostic.Disposition, diagnostic.DataLossRisk, diagnostic.SuggestedAction,
                diagnostic.IsRetryable));
        }
    }

    /// <summary>Holds a rebuilt message in memory, or in a temporary file when it is large.</summary>
    private sealed class MessageWorkspace : IDisposable {
        private readonly EmailReadWorkspace? _files;

        internal MessageWorkspace(long expectedLength) {
            if (expectedLength <= MaximumMemoryMessageLength) {
                Stream = new MemoryStream();
                return;
            }
            _files = new EmailReadWorkspace();
            Stream = new FileStream(_files.CreateInputPath(), FileMode.CreateNew, FileAccess.ReadWrite, FileShare.None);
        }

        internal Stream Stream { get; }

        public void Dispose() {
            Stream.Dispose();
            _files?.Dispose();
        }
    }
}
