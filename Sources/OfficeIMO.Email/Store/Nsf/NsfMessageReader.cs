namespace OfficeIMO.Email.Store;

/// <summary>Turns one note into the shared message model.</summary>
internal sealed partial class NsfMessageReader {
    private const int MaximumFormLength = ushort.MaxValue;
    private const long MaximumMemoryMessageLength = 16L * 1024 * 1024;

    private static readonly Dictionary<string, NsfNoteKind> OtherForms = new Dictionary<string, NsfNoteKind>(StringComparer.OrdinalIgnoreCase) {
        ["Appointment"] = NsfNoteKind.Appointment, ["Task"] = NsfNoteKind.Task, ["Person"] = NsfNoteKind.Contact, ["Group"] = NsfNoteKind.Group,
        // The answers to an invitation, which Notes counts here and does not show.
        ["(ReplyNotice)"] = NsfNoteKind.Other
    };
    private static readonly HashSet<string> MailForms = new HashSet<string>(StringComparer.OrdinalIgnoreCase) {
        "Memo", "Reply", "Reply With History", "NonDelivery Report", "Delivery Report", "Return Receipt", "Phone Message"
    };

    private readonly NsfDatabase _database;
    private readonly EmailStoreReaderOptions _options;
    private readonly NsfNoteKind _kind;
    private readonly string _bodyField;
    private readonly string _location;
    private readonly Action<EmailDiagnostic> _report;
    private readonly List<EmailDiagnostic> _losses = new List<EmailDiagnostic>();
    private readonly CancellationToken _cancellationToken;
    private int _unavailableParts;
    // True when content is missing that can include attachments the document does not list.
    private bool _attachmentsIncomplete;

    internal NsfMessageReader(NsfDatabase database, NsfNoteKind kind, EmailStoreReaderOptions options, string location,
        Action<EmailDiagnostic> report, CancellationToken cancellationToken) {
        _database = database;
        _kind = kind;
        _bodyField = kind is NsfNoteKind.Contact or NsfNoteKind.Group ? "Comment" : "Body";
        _options = options;
        _location = location;
        _report = diagnostic => {
            if (EmailStoreFidelityProjection.HasLoss(diagnostic)) _losses.Add(diagnostic);
            report(diagnostic);
        };
        _cancellationToken = cancellationToken;
    }

    /// <summary>Decides from the item table and a few short fields what a document is.</summary>
    internal static NsfNoteKind Classify(NsfNote note, CancellationToken cancellationToken) {
        note.LoadItems(cancellationToken);
        if (note.IsHidden || note.Items.Any(item => item.Is("$Name"))) return NsfNoteKind.Other;
        bool isMime = HasMimeBody(note, "Body");
        // This runs for every document, so it never loads the content that is stored apart from the fields.
        string form;
        string notice = string.Empty;
        try {
            form = ReadShortText("Form");
            if (string.Equals(form, "Notice", StringComparison.OrdinalIgnoreCase)) notice = ReadShortText("NoticeType");
        } catch (OfficeLimitExceededException) {
            if (isMime) return NsfNoteKind.Message;
            throw NsfSource.Invalid("The form name of a note has an invalid size.");
        }
        if (OtherForms.TryGetValue(form, out NsfNoteKind kind)) return kind;
        // An invitation that was accepted can stay a notice. It is in the calendar, and the answer to it is not.
        if (notice is "A" or "P" && NsfCalendarIndex.HasValue(note, "CalendarDateTime")) return NsfNoteKind.Appointment;
        if (isMime || MailForms.Contains(form)) return NsfNoteKind.Message;
        return note.Items.Any(item => item.Is("From")) &&
            note.Items.Any(item => item.Is("SendTo") || item.Is("PostedDate") || item.Is("DeliveredDate")) ? NsfNoteKind.Message : NsfNoteKind.Other;

        string ReadShortText(string name) => new NsfFields(note, MaximumFormLength, cancellationToken)
            .Texts(note.Items.Where(item => item.IsSummary && item.Is(name)).Take(1)).FirstOrDefault()?.Trim() ?? string.Empty;
    }

    private static bool HasMimeBody(NsfNote note, string bodyField) =>
        note.Items.Any(item => item.Is(bodyField) && item.Field.Type == NsfItemType.MimePart);

    internal EmailStoreItemSummary ReadSummary(NsfNote note) {
        var fields = CreateFields(note, _options.MaxDecodedPropertyBytes);
        // A body that is damaged or over the limit does not stop a search that only needs the fields. MIME parts have a
        // limit of their own, because the first one continues the header. Another body is read after the fields.
        bool isBodyReadable = true;
        bool hasOtherContent = false;
        var parts = new List<NsfValue>();
        if (HasMimeBody(note, _bodyField)) {
            note.SeparateBody = _bodyField;
            try {
                hasOtherContent = ReadMimeParts(note, fields, parts);
            } catch (Exception exception) when (IsUnreadable(exception)) {
                isBodyReadable = false;
            }
        }
        EmailDocument document;
        if (parts.Count > 0 || !isBodyReadable) {
            document = ReadEnvelope(note, fields, parts);
            // The internet header can use up the limit. The other fields only add to it, so those that do not fit are left out.
            fields.SkipOverLimit();
        } else {
            document = new EmailDocument { MessageClass = "IPM.Note" };
        }
        ApplyFields(document, note, fields);
        if (fields.OverLimitFields?.Count > 0) {
            ReportUnavailable("Fields of the message are over the limit and were left out: " +
                string.Join(", ", fields.OverLimitFields) + ".");
        }
        return new EmailStoreItemSummary(document, isBodyReadable ? HasAttachments(note, fields, parts, hasOtherContent) : null,
            isRead: null, isHeaderOnly: false);
    }

    /// <summary>Reads the summary of a calendar entry, task, contact or group without its text.</summary>
    internal EmailStoreItemSummary ReadSummary(IReadOnlyList<NsfNote> notes, Func<string, EmailAddress?> findAddress) {
        foreach (NsfNote note in notes) note.SeparateBody = _bodyField;
        List<NsfCalendarNote> entry = ReadNotes(notes, _options.MaxDecodedPropertyBytes, skipOverLimit: true, out NsfCalendarNote content, out NsfCalendarNote? parent);
        List<NsfCalendarNote> all = WithParent(entry, parent).ToList();
        EmailDocument document = ReadOther(new EmailDocument(), entry, content, parent, Array.Empty<NsfRichTextImage>(), new List<NsfAttachment>(),
            options: null, _options.MaxDecodedPropertyBytes, findAddress);
        ReportFieldState(all.Select(note => note.Fields));
        ReportUnavailableFields(all.Select(note => note.Fields));
        string[] left = all.SelectMany(note => note.Fields.OverLimitFields ?? Enumerable.Empty<string>()).Distinct().ToArray();
        if (left.Length > 0) ReportUnavailable("Fields of the item are over the limit and were left out: " + string.Join(", ", left) + ".");
        bool? hasAttachments = false;
        foreach (NsfCalendarNote note in all) {
            bool? state = HasAttachments(note);
            if (state != false) hasAttachments = state;
            if (state == true) break;
        }
        return new EmailStoreItemSummary(document, hasAttachments, isRead: null, isHeaderOnly: false);
    }

    private bool? HasAttachments(NsfCalendarNote note) {
        try {
            if (_kind == NsfNoteKind.Contact &&
                ReadRichTextItems(note.Fields, "Photograph", _options.MaxDecodedPropertyBytes, out _)?.Images.Count > 0) return true;
            var parts = new List<NsfValue>();
            bool hasOtherContent = ReadMimeParts(note.Note, note.Fields, parts);
            bool? result = HasAttachments(note.Note, note.Fields, parts, hasOtherContent);
            return result == false && IsPhotographMissing(note.Fields) ? null : result;
        } catch (Exception exception) when (IsUnreadable(exception)) {
            return null;
        }
    }

    private static bool IsUnreadable(Exception exception) => exception is InvalidDataException or OfficeLimitExceededException;

    /// <summary>Reads the internet header, or returns an empty message that the fields of the note fill.</summary>
    private EmailDocument ReadEnvelope(NsfNote note, NsfFields fields, List<NsfValue> parts) {
        using var headers = new MemoryStream();
        var writer = new NsfMimeWriter(fields, Array.Empty<NsfAttachment>(), headers, _options.MaxMessageBytes, _cancellationToken);
        var diagnostics = new List<EmailDiagnostic>();
        try {
            string? failure = writer.WriteHeaders(note, skipOverLimit: true);
            if (failure != null) ReportUnavailable("An internet header field cannot be read: " + failure);
            try {
                writer.WriteParts(parts, headersOnly: true);
            } catch (InvalidDataException) {
                // The header fields of the note remain. The state of the attachments shows the damaged part.
            }
            headers.Position = 0;
            EmailDocument document = MimeHeaderParser.ReadEnvelope(headers, EmailStoreMessageReader.CreateOptions(_options),
                diagnostics, _cancellationToken);
            CopyDiagnostics(diagnostics);
            return document;
        } catch (Exception exception) when (IsUnreadable(exception)) {
            ReportUnavailable("The internet header fields cannot be read: " + exception.Message);
            return new EmailDocument { MessageClass = "IPM.Note" };
        }
    }

    /// <summary>Tells whether reading the message returns attachments, or null when content is missing that can include some.</summary>
    private bool? HasAttachments(NsfNote note, NsfFields fields, List<NsfValue> parts, bool hasOtherContent) {
        bool isComplete = !hasOtherContent && !IsBodyEncrypted(note, parts.Count > 0) && !IsTruncated(note, fields) && !HasOnlyStoredForm(note) &&
            !note.Items.Any(IsMissingContent);
        try {
            List<NsfAttachment> attachments = ReadAttachments(fields, out bool isReadable);
            isComplete &= isReadable;
            if (parts.Count > 0) {
                using var structure = new MemoryStream();
                var writer = new NsfMimeWriter(fields, attachments, structure, _options.MaxMessageBytes, _cancellationToken);
                writer.WriteHeaders(note);
                writer.WriteStructure(parts);
                using EmailReadResult result = EmailStoreMessageReader.Read(structure.ToArray(), _options, _cancellationToken,
                    includeAttachmentContent: false, includeEmbeddedMessages: false);
                if (result.Document.Attachments.Count > 0) return true;
                attachments.RemoveAll(writer.UsedAttachments.Contains);
            }
            if (attachments.Any(attachment => !attachment.IsMessageText)) return true;
            if (parts.Count == 0) {
                NsfRichText? body = ReadRichTextItems(fields, _bodyField, _options.MaxDecodedPropertyBytes, out bool hasOtherFormats);
                if (body?.Images.Count > 0) return true;
                isComplete &= !hasOtherFormats && (body == null || !body.IsDamaged && body.UnsupportedImageCount == 0);
            }
        } catch (Exception exception) when (IsUnreadable(exception)) {
            // Reading the message reports the damaged part or the limit.
            isComplete = false;
        }
        return isComplete ? false : null;
    }

    /// <param name="notes">The note of the item, or all notes of a repeating calendar entry.</param>
    /// <param name="itemId">Identifier of the item.</param>
    /// <param name="folderId">Folder in which the item is listed.</param>
    /// <param name="folders">Paths of all Notes folders with the item.</param>
    /// <param name="findAddress">Finds the internet address of a contact in this database by its Notes name.</param>
    /// <param name="options">Parts to read.</param>
    /// <param name="resources">Keeps temporary files until the session ends.</param>
    internal EmailStoreItem ReadItem(IReadOnlyList<NsfNote> notes, string itemId, string folderId, string[] folders,
        Func<string, EmailAddress?> findAddress, EmailStoreItemReadOptions options, EmailStoreReadResources resources) {
        long maximumDecodedBytes = Math.Min(options.MaxDecodedPropertyBytes ?? _options.MaxDecodedPropertyBytes,
            _options.MaxDecodedPropertyBytes);
        bool includeAttachments = options.Includes(EmailStoreItemReadParts.AttachmentContent);
        bool includeEmbedded = options.Includes(EmailStoreItemReadParts.EmbeddedItems);
        List<NsfCalendarNote> entry = ReadNotes(notes, maximumDecodedBytes, skipOverLimit: false, out NsfCalendarNote content,
            out NsfCalendarNote? parent);
        NsfNote note = content.Note;
        NsfFields fields = content.Fields;
        List<NsfAttachment> attachments = ReadAttachments(fields, out bool isComplete);
        if (!isComplete) ReportUnavailable("The description of a file is damaged.", attachmentsIncomplete: true);
        var parts = new List<NsfValue>();
        bool hasOtherContent = ReadMimeParts(note, fields, parts);
        ReportEncryption(note, hasMimeParts: parts.Count > 0);

        EmailReadResult? result = null;
        EmailReadResult? files = null;
        IReadOnlyList<NsfRichTextImage> pictures = Array.Empty<NsfRichTextImage>();
        try {
            if (parts.Count > 0) {
                result = ReadMimeMessage(note, fields, parts, attachments, options, maximumDecodedBytes);
                if (hasOtherContent) ReportOtherContent();
            } else {
                result = new EmailReadResult(new EmailDocument { Format = EmailFileFormat.Unknown }, Array.Empty<EmailDiagnostic>(), 0);
                pictures = ReadRichText(result.Document, fields, maximumDecodedBytes);
            }
            EmailDocument document = result.Document;
            if (_kind == NsfNoteKind.Message) ApplyFields(document, note, fields);
            else {
                document = ReadOther(document, entry, content, parent, pictures, attachments, options, maximumDecodedBytes, findAddress);
                NsfFields[] read = WithParent(entry, parent).Select(part => part.Fields).ToArray();
                ReportFieldState(read);
                ReportUnavailableFields(read);
            }
            CheckAttachmentLimits(document, pictures, attachments);
            if (includeAttachments && options.PreferStreamingAttachmentContent && pictures.Count + attachments.Count > 0) {
                // The session keeps the files. Until it does, disposing this result deletes them.
                files = CreateFileOwner(out EmailReadWorkspace workspace);
                AddAttachments(document, pictures, attachments, includeContent: true, workspace);
            } else {
                AddAttachments(document, pictures, attachments, includeAttachments, workspace: null);
            }
            if (document.Contact != null) document.Contact.HasPicture = document.Attachments.Any(attachment => attachment.IsContactPhoto);
            if (note.Items.Any(IsMissingContent))
                ReportUnavailable("The database has no value for a part of the message.", attachmentsIncomplete: true);
            foreach (NsfCalendarNote part in WithParent(entry, parent)) if (part != content) ReportNoteState(part.Note, part.Fields);
            ReportNoteState(note, fields);
            if (HasOnlyStoredForm(note)) ReportStoredForm(fields);

            document.Properties["EmailStore:Format"] = EmailStoreFormat.Nsf.ToString();
            document.Properties["EmailStore:FolderId"] = folderId;
            document.Properties["EmailStore:ItemId"] = itemId;
            if (folders.Length > 0) document.Properties["Nsf:Folders"] = folders;
            if (_unavailableParts > 0) document.Properties["Nsf:UnavailablePartCount"] = _unavailableParts;
            if (_attachmentsIncomplete) document.Properties["Nsf:AttachmentsIncomplete"] = true;

            if (_calendarState != CalendarState.None) {
                // An export writes the calendar as it is while the item is unchanged. One without all people is written again.
                document.MimeSemanticSourceModelFingerprint = _calendarState == CalendarState.Complete
                    ? EmailDocumentStateFingerprint.TryCompute(document) ?? Array.Empty<byte>() : Array.Empty<byte>();
            }

            EmailStoreItemReadParts loaded = EmailStoreItemReadParts.All;
            if (!includeAttachments) loaded &= ~EmailStoreItemReadParts.AttachmentContent;
            if (!includeEmbedded) loaded &= ~EmailStoreItemReadParts.EmbeddedItems;
            var item = new EmailStoreItem(itemId, folderId, document, loadedParts: loaded, format: EmailStoreFormat.Nsf) { SourceLosses = _losses };
            resources.Adopt(result, files, document);
            return item;
        } finally {
            result?.Dispose();
            files?.Dispose();
        }
    }

    private static EmailReadResult CreateFileOwner(out EmailReadWorkspace workspace) {
        workspace = new EmailReadWorkspace();
        return new EmailReadResult(new EmailDocument(), Array.Empty<EmailDiagnostic>(), 0, workspace);
    }

    private void AddAttachments(EmailDocument document, IReadOnlyList<NsfRichTextImage> pictures, List<NsfAttachment> attachments,
        bool includeContent, EmailReadWorkspace? workspace) {
        foreach (NsfRichTextImage picture in pictures) document.AttachmentList.Add(CreatePicture(picture, includeContent, workspace));
        foreach (NsfAttachment attachment in attachments) document.AttachmentList.Add(CreateAttachment(attachment, includeContent, workspace));
    }

    /// <summary>Applies the limits to MIME attachments, pictures and files together, before their content is copied.</summary>
    private void CheckAttachmentLimits(EmailDocument document, IReadOnlyList<NsfRichTextImage> pictures, List<NsfAttachment> attachments) {
        int count = document.Attachments.Count + pictures.Count + attachments.Count;
        if (count > _options.MaxAttachments) {
            throw EmailStoreLimit.Exceeded(nameof(EmailStoreReaderOptions.MaxAttachments), count, _options.MaxAttachments);
        }
        long total = EmailStoreAttachmentBudget.Measure(document, _options.MaxTotalAttachmentBytes);
        foreach (long length in pictures.Select(picture => (long)picture.Content.Length).Concat(attachments.Select(file => file.Length))) {
            if (length > _options.MaxAttachmentBytes) {
                throw EmailStoreLimit.Exceeded(nameof(EmailStoreReaderOptions.MaxAttachmentBytes), length, _options.MaxAttachmentBytes);
            }
            total += length;
        }
        if (total > _options.MaxTotalAttachmentBytes) {
            throw EmailStoreLimit.Exceeded(nameof(EmailStoreReaderOptions.MaxTotalAttachmentBytes), total, _options.MaxTotalAttachmentBytes);
        }
    }

    private NsfFields CreateFields(NsfNote note, long maximumDecodedBytes) {
        note.LoadItems(_cancellationToken);
        if (note.Items.Count > _options.MaxPropertiesPerItem) {
            throw EmailStoreLimit.Exceeded(nameof(EmailStoreReaderOptions.MaxPropertiesPerItem),
                note.Items.Count, _options.MaxPropertiesPerItem);
        }
        return new NsfFields(note, maximumDecodedBytes, _cancellationToken);
    }

    /// <param name="note">Note with the parts.</param>
    /// <param name="fields">Values of the note.</param>
    /// <param name="parts">Receives the parts, also those before a part that cannot be read.</param>
    /// <returns>True when a MIME message also has readable body items in another format.</returns>
    private bool ReadMimeParts(NsfNote note, NsfFields fields, List<NsfValue> parts) {
        bool hasOtherContent = false;
        foreach (NsfNote.NsfItemEntry item in note.Items) {
            if (!item.Is(_bodyField) || item.IsEncrypted || item.IsPlaceholder) continue;
            NsfValue value = fields.Read(item);
            if (value.Type == NsfItemType.MimePart) parts.Add(value);
            else if (value.Length > 0) hasOtherContent = true;
        }
        return hasOtherContent && parts.Count > 0;
    }

    /// <summary>Reads the descriptions of the stored files.</summary>
    /// <remarks>A file can hold a body instead of an attachment, which only the MIME parts tell. The attachment limits
    /// therefore apply later. The message limit covers the files that belong to MIME parts.</remarks>
    private List<NsfAttachment> ReadAttachments(NsfFields fields, out bool isComplete) {
        isComplete = true;
        var attachments = new List<NsfAttachment>();
        foreach (NsfNote.NsfItemEntry item in fields.Named("$FILE")) {
            if (item.IsPlaceholder) continue;
            NsfAttachment? attachment;
            try {
                attachment = NsfAttachment.Read(_database, fields.Read(item), item.IsEncrypted);
            } catch (InvalidDataException) {
                isComplete = false;
                continue;
            }
            if (attachment == null) continue;
            if (attachment.HasDamagedTime) fields.ReportDamagedValue();
            attachments.Add(attachment);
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

    /// <summary>True for a body or file of which the database only has the field, not the value.</summary>
    private bool IsMissingContent(NsfNote.NsfItemEntry item) => item.IsPlaceholder && (item.Is(_bodyField) || item.Is("$FILE"));

    private bool IsBodyEncrypted(NsfNote note, bool hasMimeParts) =>
        note.Items.Any(item => item.IsEncrypted && item.Is(_bodyField) || !hasMimeParts && item.Is("$SealData"));

    private void ReportEncryption(NsfNote note, bool hasMimeParts) {
        if (!IsBodyEncrypted(note, hasMimeParts)) return;
        _unavailableParts++;
        _attachmentsIncomplete = true;
        _report(EmailDiagnostic.ForStore("EMAIL_STORE_NSF_MESSAGE_ENCRYPTED",
            "The message body is encrypted for its recipients and is not available without the Notes ID file.",
            OfficeDiagnosticSeverity.Warning, _location, OfficeConversionLossKind.Omission, operation: "read-item",
            suggestedAction: "Open the message in Notes with the recipient's ID and save it without encryption."));
    }

    /// <summary>True for a message without a body that shows the text of a form, of which it has a copy.</summary>
    private bool HasOnlyStoredForm(NsfNote note) =>
        _kind == NsfNoteKind.Message && !note.Items.Any(item => item.Is(_bodyField) && (item.HasContent || item.IsPlaceholder)) &&
        note.Items.Any(item => (item.Is("$Body") || item.Is("$Body_StoredForm")) && item.HasContent);

    // The form mixes its text with fields, formulas and conditions that hide paragraphs, so the text that Notes shows is not certain.
    private void ReportStoredForm(NsfFields fields) {
        string? name = (fields.Text("$TITLE") ?? fields.Text("$TITLE_StoredForm"))?.Split('|')[0].Trim();
        _unavailableParts++;
        _attachmentsIncomplete = true;
        _report(EmailDiagnostic.ForStore("EMAIL_STORE_NSF_STORED_FORM", "The message has no body of its own. Its text is in the form " +
            (string.IsNullOrEmpty(name) ? string.Empty : "\"" + name + "\" ") + "that is stored with the message, which cannot be read.",
            OfficeDiagnosticSeverity.Warning, _location, OfficeConversionLossKind.Omission, operation: "read-item",
            suggestedAction: "Open the message in Notes to see its text."));
    }

    private void ReportOtherContent() =>
        ReportUnavailable("A part of the message body is stored in another format and was left out.", attachmentsIncomplete: true);

    /// <summary>Reads the body and returns the pictures inside it.</summary>
    private IReadOnlyList<NsfRichTextImage> ReadRichText(EmailDocument document, NsfFields fields, long maximumDecodedBytes) {
        NsfRichText? body = ReadRichTextItems(fields, _bodyField, maximumDecodedBytes, out bool hasOtherContent);
        if (hasOtherContent) ReportOtherContent();
        if (body == null) {
            List<string> text = fields.Texts(_bodyField);
            if (text.Count > 0) document.Body.Text = string.Join("\r\n", text).Replace("\r\n", "\n").Replace("\n", "\r\n");
            return Array.Empty<NsfRichTextImage>();
        }

        document.Body.Text = body.GetText();
        document.Body.Html = body.GetHtml();
        string left = body.HasDocumentLinks ? "Links to other Notes documents and some formatting were left out."
            : "Some formatting was left out.";
        _report(EmailDiagnostic.ForStore("EMAIL_STORE_NSF_RICH_TEXT_SIMPLIFIED",
            "The Notes rich text was converted to plain text and basic HTML. " + left,
            OfficeDiagnosticSeverity.Information, _location));
        if (body.HasUnknownCharacters) ReportUnknownCharacters();
        if (body.UnsupportedImageCount > 0) {
            ReportUnavailable(body.UnsupportedImageCount.ToString(CultureInfo.InvariantCulture) +
                " pictures have a format that cannot be read and were left out.", attachmentsIncomplete: true);
        }
        if (body.IsDamaged) {
            _unavailableParts++;
            _attachmentsIncomplete = true;
            _report(EmailDiagnostic.ForStore("EMAIL_STORE_NSF_RICH_TEXT_DAMAGED",
                "A part of the rich text has an invalid structure and was left out.", OfficeDiagnosticSeverity.Warning, _location,
                OfficeConversionLossKind.Omission, operation: "read-item"));
        }
        return body.Images;
    }

    /// <param name="fields">Values of the note.</param>
    /// <param name="name">Name of the field.</param>
    /// <param name="maximumDecodedBytes">Most bytes the decoded body may use.</param>
    /// <param name="hasOtherContent">True when the body has a value that the result leaves out.</param>
    /// <returns>The rich text, or null when the body has none.</returns>
    private NsfRichText? ReadRichTextItems(NsfFields fields, string name, long maximumDecodedBytes, out bool hasOtherContent) {
        NsfRichText? body = null;
        bool hasText = false;
        hasOtherContent = false;
        foreach (NsfNote.NsfItemEntry item in fields.Named(name)) {
            if (item.IsEncrypted || item.IsPlaceholder) continue;
            NsfValue value = fields.Read(item);
            if (value.Type != NsfItemType.Composite) {
                if (value.Type is NsfItemType.Text or NsfItemType.TextList or NsfItemType.Rfc822Text) hasText = true;
                else if (value.Length > 0) hasOtherContent = true;
                continue;
            }
            body ??= new NsfRichText(maximumDecodedBytes);
            body.Append(value, _cancellationToken);
        }
        hasOtherContent |= body != null && hasText;
        body?.Finish();
        return body;
    }

    private static EmailAttachment CreatePicture(NsfRichTextImage picture, bool includeContent, EmailReadWorkspace? workspace) {
        var attachment = new EmailAttachment {
            FileName = picture.FileName,
            ContentType = picture.ContentType,
            ContentId = picture.ContentId,
            IsInline = true,
            IsMimeRelated = true,
            Length = picture.Content.Length
        };
        if (!includeContent) return attachment;
        if (workspace == null) {
            attachment.Content = picture.Content;
        } else {
            string path = workspace.CreateContentPath();
            File.WriteAllBytes(path, picture.Content);
            attachment.ContentSource = workspace.RegisterContent(path, path, picture.Content.Length);
        }
        return attachment;
    }

    private EmailAttachment CreateAttachment(NsfAttachment source, bool includeContent, EmailReadWorkspace? workspace) {
        var attachment = new EmailAttachment {
            FileName = source.Name,
            Length = source.Length,
            CreatedDate = source.Created,
            ModifiedDate = source.Modified,
            IsHidden = source.IsMessageText,
            IsContactPhoto = IsContactPhoto(source)
        };
        if (source.HasUnknownCharacters) ReportUnknownCharacters();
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
        document.MessageClass ??= "IPM.Note";
        document.Subject ??= fields.Text("Subject");
        document.MessageId ??= fields.Text("$MessageID");
        // The stored dates are read even when the header has them, so that a damaged one is reported.
        DateTimeOffset? posted = fields.Time("PostedDate");
        DateTimeOffset? delivered = fields.Time("DeliveredDate");
        document.Date ??= posted;
        document.ReceivedDate ??= delivered;
        if (document.From == null) {
            EmailAddress? author = Addresses(fields, "From", "INetFrom").FirstOrDefault();
            EmailAddress? principal = Addresses(fields, "Principal", "INetPrincipal").FirstOrDefault();
            document.From = principal ?? author;
            if (principal != null && author != null && !string.Equals(principal.RawValue, author.RawValue, StringComparison.OrdinalIgnoreCase))
                document.Sender ??= author;
        }
        AddMissingRecipients(document, fields, "SendTo", "INetSendTo", EmailRecipientKind.To);
        AddMissingRecipients(document, fields, "CopyTo", "INetCopyTo", EmailRecipientKind.Cc);
        AddMissingRecipients(document, fields, "BlindCopyTo", "INetBlindCopyTo", EmailRecipientKind.Bcc);
        AddMissingRecipients(document, fields, "ReplyTo", "INetReplyTo", EmailRecipientKind.ReplyTo);

        EmailMessageMetadata metadata = document.MessageMetadata;
        metadata.InReplyToId ??= fields.Text("In_Reply_To");
        metadata.InternetReferences ??= fields.Text("References");
        // Drafts have neither been sent nor delivered.
        metadata.IsDraft = !fields.Has("PostedDate") && !fields.Has("DeliveredDate");
        bool isNotice = document.Appointment == null && string.Equals(fields.Text("Form"), "Notice", StringComparison.OrdinalIgnoreCase);
        if (isNotice) ApplyNotice(document, new NsfCalendarNote(note, fields));
        ApplyMetadata(document, note, fields);
        if (isNotice) ReportUnavailableFields(new[] { fields });
        ReportFieldState(new[] { fields });
    }

    /// <summary>Reads what all kinds of notes have.</summary>
    private void ApplyMetadata(EmailDocument document, NsfNote note, NsfFields fields) {
        EmailMessageMetadata metadata = document.MessageMetadata;
        metadata.CreatedDate ??= fields.Time("$Created");
        DateTimeOffset? modified = note.ReadModified(out bool isModifiedDamaged);
        metadata.ModifiedDate ??= modified;
        if (isModifiedDamaged) fields.ReportDamagedValue();
        metadata.Importance ??= fields.Text("Importance") switch {
            "1" => EmailMessageImportance.High,
            "2" => EmailMessageImportance.Normal,
            "3" => EmailMessageImportance.Low,
            _ => null
        };
        var categories = new HashSet<string>(metadata.Categories, StringComparer.OrdinalIgnoreCase);
        foreach (string category in fields.Texts("Categories")) {
            if (!string.IsNullOrWhiteSpace(category) && categories.Add(category)) metadata.Categories.Add(category);
        }
    }

    /// <summary>Reports fields without a value. The text and files have reports of their own.</summary>
    private void ReportUnavailableFields(IEnumerable<NsfFields> notes) {
        string[] names = notes.SelectMany(fields => fields.UnavailableFields ?? Enumerable.Empty<string>())
            .Where(name => !string.Equals(name, _bodyField, StringComparison.OrdinalIgnoreCase)).Distinct(StringComparer.OrdinalIgnoreCase).ToArray();
        if (names.Length > 0) ReportUnavailable("Fields of the item are encrypted or not in the database: " + string.Join(", ", names) + ".");
    }

    /// <summary>Reports damaged fields once for all notes of an item, after everything has been read from them.</summary>
    private void ReportFieldState(IEnumerable<NsfFields> notes) {
        NsfFields[] all = notes.ToArray();
        if (all.Any(fields => fields.HasUnknownCharacters)) ReportUnknownCharacters();
        if (!all.Any(fields => fields.HasDamagedValues)) return;
        _unavailableParts++;
        _report(EmailDiagnostic.ForStore("EMAIL_STORE_NSF_FIELD_DAMAGED",
            "A field of the message is damaged. A header field, recipient or other value can be missing.", OfficeDiagnosticSeverity.Warning,
            _location, OfficeConversionLossKind.Omission, operation: "read-item"));
    }

    private static void AddMissingRecipients(EmailDocument document, NsfFields fields, string name, string internetName,
        EmailRecipientKind kind) {
        if (document.RecipientList.Any(recipient => recipient.Kind == kind)) return;
        foreach (EmailAddress address in Addresses(fields, name, internetName))
            document.RecipientList.Add(new EmailRecipient(kind, address));
    }

    /// <summary>Reads Notes names and adds the internet addresses when the message has one for each name.</summary>
    internal static IEnumerable<EmailAddress> Addresses(NsfFields fields, string name, string internetName) {
        List<string> values = fields.Texts(name).Where(value => !string.IsNullOrWhiteSpace(value)).ToList();
        List<string> internet = fields.Texts(internetName);
        if (values.Count == 0) {
            foreach (string value in internet) if (value.IndexOf('@') > 0) yield return CreateAddress(value.Trim(), null);
            yield break;
        }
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
    internal static string Abbreviate(string value) {
        if (!value.StartsWith("CN=", StringComparison.OrdinalIgnoreCase)) return value;
        string[] components = value.Split('/');
        for (int index = 0; index < components.Length; index++) {
            int equals = components[index].IndexOf('=');
            if (equals > 0 && equals <= 2) components[index] = components[index].Substring(equals + 1);
        }
        return string.Join("/", components);
    }

    private static bool IsTruncated(NsfNote note, NsfFields fields) => note.IsTruncated || fields.Has("$DocBytesTruncated");

    private void ReportNoteState(NsfNote note, NsfFields fields) {
        if (!IsTruncated(note, fields)) return;
        _unavailableParts++;
        _attachmentsIncomplete = true;
        _report(EmailDiagnostic.ForStore("EMAIL_STORE_NSF_MESSAGE_TRUNCATED",
            "Notes replicated only a part of this message. Attachments or a part of the body are missing in the database.",
            OfficeDiagnosticSeverity.Warning, _location, OfficeConversionLossKind.Omission, operation: "read-item",
            suggestedAction: "Replicate the complete message in Notes and read the database again."));
    }

    private void ReportUnavailable(string reason, bool attachmentsIncomplete = false) {
        _unavailableParts++;
        _attachmentsIncomplete |= attachmentsIncomplete;
        _report(EmailDiagnostic.ForStore("EMAIL_STORE_NSF_CONTENT_UNAVAILABLE", reason, OfficeDiagnosticSeverity.Warning, _location,
            OfficeConversionLossKind.Omission, operation: "read-item"));
    }

    private void ReportUnknownCharacters() {
        _unavailableParts++;
        _report(EmailDiagnostic.ForStore("EMAIL_STORE_NSF_TEXT_UNMAPPED", "Some characters have no known mapping and were replaced.",
            OfficeDiagnosticSeverity.Warning, _location, OfficeConversionLossKind.Omission, operation: "read-item"));
    }

    private void CopyDiagnostics(IEnumerable<EmailDiagnostic> diagnostics) {
        foreach (EmailDiagnostic diagnostic in diagnostics) {
            string location = diagnostic.Location == null ? _location : _location + "/" + diagnostic.Location;
            _report(diagnostic.InStore(location));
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
