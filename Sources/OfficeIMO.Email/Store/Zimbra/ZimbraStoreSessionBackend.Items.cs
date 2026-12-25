using OfficeIMO.Email;

namespace OfficeIMO.Email.Store;

internal sealed partial class ZimbraStoreSessionBackend {
    private readonly Dictionary<long, KeyValuePair<string, string?>?> _addresses = new Dictionary<long, KeyValuePair<string, string?>?>();
    private ZimbraArchiveItem? _partsSource;
    private IReadOnlyList<KeyValuePair<OutlookItemKind, Func<string>>> _parts = Array.Empty<KeyValuePair<OutlookItemKind, Func<string>>>();

    public EmailStoreItem ReadItem(EmailStoreItemReference reference, EmailStoreItemReadOptions options,
        CancellationToken cancellationToken) {
        ArgumentNullException.ThrowIfNull(options);
        cancellationToken.ThrowIfCancellationRequested();
        Item item = GetItem(reference);
        ZimbraItemMetadata? metadata = _archive.ReadMetadata(item.Source);
        EmailDocument document;
        var budget = new DecodedBudget(Math.Min(options.MaxDecodedPropertyBytes ?? long.MaxValue, _options.MaxDecodedPropertyBytesPerItem));
        try {
            document = item.Kind == OutlookItemKind.Message
                ? ReadMessage(item, options, budget, cancellationToken)
                : metadata == null
                    ? ReadPart(item, options, budget, cancellationToken)
                    : item.Kind == OutlookItemKind.Contact
                        ? ReadContact(item, metadata, options, budget, cancellationToken)
                        : ReadCalendarItem(item, metadata, options, budget, cancellationToken);
        } catch (OfficeLimitExceededException exception) when (exception.Owner == OfficeLimitOwners.Email) {
            throw EmailStoreMessageReader.ConvertLimit(exception);
        }
        int categories = document.MessageMetadata.Categories.Count;
        ApplyMetadata(document, item, metadata, budget);
        if (document.Attachments.Any(static attachment => attachment.IsProjectedSemanticContent) && item.Kind != OutlookItemKind.Message) {
            // The stored calendar or card stands for the finished item, so an export keeps its unmodeled properties. It does not
            // hold Zimbra tags: a tagged item never matches, so its content is regenerated with them and reported,
            // as is one that was read incompletely.
            document.MimeSemanticSourceModelFingerprint = document.MessageMetadata.Categories.Count == categories &&
                document.MimeSemanticSourceModelFingerprint is not { Length: 0 }
                ? EmailDocumentStateFingerprint.TryCompute(document) ?? Array.Empty<byte>()
                : Array.Empty<byte>();
        }
        EmailStoreItemReadParts loaded = EmailStoreItemReadParts.All;
        if (!options.Includes(EmailStoreItemReadParts.AttachmentContent)) loaded &= ~EmailStoreItemReadParts.AttachmentContent;
        if (!options.Includes(EmailStoreItemReadParts.EmbeddedItems)) loaded &= ~EmailStoreItemReadParts.EmbeddedItems;
        return new EmailStoreItem(item.Id, item.Folder.Id, document, loadedParts: loaded, format: Format);
    }

    private EmailDocument ReadMessage(Item item, EmailStoreItemReadOptions options, DecodedBudget budget, CancellationToken cancellationToken) {
        using var content = new EmailStoreSegmentStream(_archive.Content, item.Source.ContentOffset, item.Source.ContentLength);
        using EmailReadResult result = EmailStoreMessageReader.Read(content, _options, cancellationToken,
            options.Includes(EmailStoreItemReadParts.AttachmentContent), budget.Remaining,
            options.Includes(EmailStoreItemReadParts.EmbeddedItems), options.PreferStreamingAttachmentContent);
        _resources.Adopt(result);
        AddDiagnostics(result.Diagnostics, item.Id);
        return result.Document;
    }

    private EmailDocument ReadContact(Item item, ZimbraItemMetadata metadata, EmailStoreItemReadOptions options,
        DecodedBudget budget, CancellationToken cancellationToken) {
        var document = new EmailDocument { OutlookItemKind = OutlookItemKind.Contact, MessageClass = "IPM.Contact", Contact = new OutlookContact() };
        ZimbraEncodedValue? encoded = ParseEncoded(metadata, item.Id, budget);
        if (encoded != null) {
            ZimbraContactProjection.Apply(document, encoded, FindAddress,
                (code, message) => _diagnostics.Add(new EmailStoreDiagnostic(code, message, OfficeDiagnosticSeverity.Warning, item.Id)));
        }
        if (!item.Source.HasContent) return document;
        // Photos and files of a contact are the parts of a MIME message, described in the same order by the metadata.
        EmailDocument content = ReadMessage(item, options, budget, cancellationToken);
        IReadOnlyList<ZimbraEncodedValue> described = encoded?["att"].Items ?? Array.Empty<ZimbraEncodedValue>();
        for (int index = 0; index < content.Attachments.Count; index++) {
            EmailAttachment attachment = content.Attachments[index];
            if (described.Count == content.Attachments.Count) {
                attachment.FileName ??= described[index]["name"].Text;
                attachment.IsContactPhoto = described[index]["field"].Text == "image";
            }
            document.AttachmentList.Add(attachment);
        }
        if (document.Contact != null && document.Attachments.Any(static attachment => attachment.IsContactPhoto)) document.Contact.HasPicture = true;
        return document;
    }

    private EmailDocument ReadCalendarItem(Item item, ZimbraItemMetadata metadata, EmailStoreItemReadOptions options,
        DecodedBudget budget, CancellationToken cancellationToken) {
        bool isTask = item.Kind == OutlookItemKind.Task;
        EmailDocument? document = null;
        if (item.Source.HasContent) {
            // The content is a digest with one message for the series and one for each changed occurrence.
            // Zimbra names the calendar part, which makes it an attachment, so attachment content is always read.
            byte[] bytes = _archive.ReadContent(item.Source, _options.MaxMessageBytes);
            using EmailReadResult result = EmailStoreMessageReader.Read(bytes, _options, cancellationToken,
                includeAttachmentContent: true, budget.Remaining);
            _resources.Adopt(result);
            AddDiagnostics(result.Diagnostics, item.Id);
            document = SelectInvites(result.Document, item.Id, budget);
            if (document != null && !options.Includes(EmailStoreItemReadParts.AttachmentContent)) {
                foreach (EmailAttachment attachment in document.Attachments) {
                    if (!attachment.IsProjectedSemanticContent) attachment.Content = null;
                }
            }
        }
        if (document == null) {
            document = new EmailDocument();
            ZimbraEncodedValue? encoded = ParseEncoded(metadata, item.Id, budget);
            bool incomplete = false;
            string? calendar = encoded == null ? null : ZimbraCalendarProjection.FromMetadata(encoded, isTask, out incomplete);
            if (calendar == null || !Project(calendar, document, item.Id)) {
                Report("EMAIL_STORE_ZIMBRA_CALENDAR_UNREADABLE", "A calendar item has no readable event or task data.", item.Id);
            } else if (item.Source.HasContent) {
                Report("EMAIL_STORE_ZIMBRA_CALENDAR_CONTENT_UNREADABLE",
                    "The calendar message could not be read; the item was rebuilt from its description, without attachments.", item.Id);
            }
            if (calendar != null) AddSource(document, calendar, "text/calendar");
            if (incomplete) {
                Report("EMAIL_STORE_ZIMBRA_CALENDAR_INCOMPLETE",
                    "The description of a calendar item holds a comment, contact, link, place, added period or longer text that was not read.", item.Id);
                document.MimeSemanticSourceModelFingerprint = Array.Empty<byte>();
            }
        }
        if (isTask) document.Task ??= new OutlookTask();
        else document.Appointment ??= new OutlookAppointment();
        document.OutlookItemKind = item.Kind;
        // The item was stored in a message but is not mail.
        document.Format = EmailFileFormat.Unknown;
        // The stored invitation keeps its scheduling method, but the item itself is the entry in the calendar.
        document.MessageClass = isTask ? "IPM.Task" : "IPM.Appointment";
        return document;
    }

    private EmailDocument? SelectInvites(EmailDocument content, string itemId, DecodedBudget budget) {
        var invites = new List<Invite>();
        bool incomplete = false;
        foreach (EmailDocument candidate in content.Attachments.Select(static attachment => attachment.EmbeddedDocument)
                     .Where(static embedded => embedded != null).Select(static embedded => embedded!).Concat(new[] { content })) {
            EmailAttachment? calendar = candidate.Attachments.FirstOrDefault(static attachment =>
                    attachment.IsProjectedSemanticContent && attachment.Content != null) ??
                candidate.Attachments.FirstOrDefault(static attachment => attachment.Content != null &&
                    string.Equals(attachment.ContentType, "text/calendar", StringComparison.OrdinalIgnoreCase));
            if (calendar == null) continue;
            var diagnostics = new List<EmailDiagnostic>();
            calendar.ContentTypeParameters.TryGetValue("charset", out string? charset);
            string text = MimeTextCodec.DecodeText(calendar.Content!, charset, diagnostics, "calendar");
            if (!calendar.IsProjectedSemanticContent) {
                // The message reader counted this part as an attachment.
                budget.Charge(text);
                AddDiagnostics(diagnostics, itemId);
                if (Project(text, candidate, itemId)) calendar.IsProjectedSemanticContent = calendar.IsMimeBodyPart = true;
            }
            if (candidate.Appointment != null || candidate.Task != null) invites.Add(new Invite(candidate, calendar, text));
            else incomplete = true;
        }
        if (invites.Count == 0) return null;
        int master = 0;
        string? combined = invites.Count == 1 ? null
            : ZimbraCalendarProjection.Combine(invites.Select(static invite => invite.Text).ToArray(), out master);
        if (incomplete || combined == null && invites.Count > 1) {
            Report("EMAIL_STORE_ZIMBRA_OCCURRENCES_UNREADABLE",
                "A calendar item has changed occurrences that could not be read, so they are missing from its series.", itemId);
        }
        EmailDocument document = invites[master].Document;
        if (combined == null) return document;
        document.Appointment = null;
        document.Task = null;
        EmailAttachment source = invites[master].Calendar;
        source.Content = new UTF8Encoding(false).GetBytes(combined);
        source.Length = source.Content.Length;
        source.ContentTypeParameters["charset"] = "utf-8";
        Project(combined, document, itemId);
        AddOccurrenceAttachments(document, invites);
        return document;
    }

    /// <summary>
    /// The shared model keeps files on the series, so those of changed occurrences join it. An occurrence usually repeats the
    /// files of its series, and those are listed once.
    /// </summary>
    private static void AddOccurrenceAttachments(EmailDocument document, List<Invite> invites) {
        using var algorithm = System.Security.Cryptography.SHA256.Create();
        string Key(EmailAttachment attachment) => string.Join("|", attachment.FileName, attachment.ContentType,
            attachment.Length.ToString(CultureInfo.InvariantCulture),
            attachment.Content == null ? string.Empty : System.Convert.ToBase64String(algorithm.ComputeHash(attachment.Content)));
        var known = new HashSet<string>(document.Attachments.Select(Key), StringComparer.Ordinal);
        foreach (Invite invite in invites) {
            if (ReferenceEquals(invite.Document, document)) continue;
            foreach (EmailAttachment attachment in invite.Document.Attachments) {
                if (!ReferenceEquals(attachment, invite.Calendar) && known.Add(Key(attachment))) document.AttachmentList.Add(attachment);
            }
        }
    }

    private EmailDocument ReadPart(Item item, EmailStoreItemReadOptions options, DecodedBudget budget, CancellationToken cancellationToken) {
        bool isContact = item.Kind == OutlookItemKind.Contact;
        string? text = null;
        try {
            text = ReadParts(item.Source, isContact, cancellationToken)[item.Part].Value();
        } catch (Exception exception) when (exception is InvalidDataException or OfficeInvalidFileException) {
            // Reported below; the other items of the file stay readable.
        }
        budget.Charge(text);
        var document = new EmailDocument();
        if (text != null && !isContact) {
            if (Project(text, document, item.Id)) {
                AddSource(document, text, "text/calendar");
                return document;
            }
        } else if (text != null) {
            var diagnostics = new List<EmailDiagnostic>();
            // The file is within the message limit. The card was written again from it, which can fold its lines more often.
            bool projected = VCardCodec.TryProject(text, document, diagnostics, "vcard", ContentLineLoadOptions.ForOwnOutput(new UTF8Encoding(false).GetBytes(text)),
                options.Includes(EmailStoreItemReadParts.AttachmentContent));
            AddDiagnostics(diagnostics, item.Id);
            if (projected) {
                AddSource(document, text, "text/vcard");
                return document;
            }
        }
        Report("EMAIL_STORE_ZIMBRA_CONTENT_INVALID", "A contact or calendar item could not be read.", item.Id);
        document.OutlookItemKind = item.Kind;
        return document;
    }

    /// <summary>Keeps the text an item was read from, as the message reader does for calendar and contact parts.</summary>
    private static void AddSource(EmailDocument document, string text, string contentType) {
        byte[] content = new UTF8Encoding(false).GetBytes(text);
        var source = new EmailAttachment {
            ContentType = contentType, Content = content, Length = content.LongLength, IsProjectedSemanticContent = true, IsMimeBodyPart = true
        };
        source.ContentTypeParameters["charset"] = "utf-8";
        document.AttachmentList.Add(source);
    }

    /// <summary>Splits a contact or calendar file. The last file stays split, since its items are read one after another.</summary>
    private IReadOnlyList<KeyValuePair<OutlookItemKind, Func<string>>> ReadParts(ZimbraArchiveItem source, bool isContact, CancellationToken cancellationToken) {
        if (ReferenceEquals(source, _partsSource)) return _parts;
        byte[] bytes = _archive.ReadContent(source, _options.MaxMessageBytes);
        // Control characters are not allowed in these files; one of them must not cost the item or the whole file.
        for (int index = 0; index < bytes.Length; index++) {
            if (bytes[index] < 0x20 && bytes[index] is not ((byte)'\t' or (byte)'\r' or (byte)'\n') || bytes[index] == 0x7F) bytes[index] = (byte)' ';
        }
        var load = ContentLineLoadOptions.ForSize(_options.MaxMessageBytes);
        IReadOnlyList<KeyValuePair<OutlookItemKind, Func<string>>> parts;
        try {
            if (isContact) {
                parts = VCardDocument.Load(bytes, load, cancellationToken).Cards.Select(static card =>
                    new KeyValuePair<OutlookItemKind, Func<string>>(OutlookItemKind.Contact, () => {
                        VCardDocument single = VCardDocument.Create();
                        single.Cards.Clear();
                        single.Cards.Add(card);
                        return single.ToVCard(new ContentLineSaveOptions { MaxOutputBytes = int.MaxValue });
                    })).ToArray();
            } else {
                parts = ZimbraCalendarProjection.Split(IcsDocument.Load(bytes, load, cancellationToken));
            }
        } catch (OfficeLimitExceededException exception) when (exception.Owner == OfficeLimitOwners.Email) {
            throw EmailStoreMessageReader.ConvertLimit(exception);
        }
        _partsSource = source;
        return _parts = parts;
    }

    private bool Project(string calendar, EmailDocument document, string itemId) {
        var diagnostics = new List<EmailDiagnostic>();
        bool projected = IcsCalendarCodec.TryProject(calendar, document, diagnostics, "calendar");
        AddDiagnostics(diagnostics, itemId);
        return projected;
    }

    private ZimbraEncodedValue? ParseEncoded(ZimbraItemMetadata metadata, string itemId, DecodedBudget budget) {
        budget.Charge(metadata.Encoded);
        ZimbraEncodedValue? encoded = ZimbraEncodedValue.TryParse(metadata.Encoded, _options.MaxPropertiesPerItem);
        if (encoded is { IsMap: true }) return encoded;
        Report("EMAIL_STORE_ZIMBRA_ITEM_METADATA_INVALID", "The type-specific data of an item could not be read.", itemId);
        return null;
    }

    private EmailAddress? FindAddress(string reference) {
        // References from other accounts carry the account identifier in front of the item number.
        if (!long.TryParse(reference, NumberStyles.Integer, CultureInfo.InvariantCulture, out long id) ||
            !_contactsById.TryGetValue(id, out ZimbraArchiveItem? source)) return null;
        // Groups can name one contact any number of times, so each is parsed once.
        if (!_addresses.TryGetValue(id, out KeyValuePair<string, string?>? known)) {
            ZimbraEncodedValue? contact = ZimbraEncodedValue.TryParse(_archive.ReadMetadata(source)?.Encoded, _options.MaxPropertiesPerItem);
            EmailAddress? found = contact == null ? null : ZimbraContactProjection.AddressOf(contact);
            _addresses[id] = known = found?.Address == null ? null : new KeyValuePair<string, string?>(found.Address, found.DisplayName);
        }
        return known == null ? null : new EmailAddress(known.Value.Key, known.Value.Value);
    }

    private void ApplyMetadata(EmailDocument document, Item item, ZimbraItemMetadata? metadata, DecodedBudget budget) {
        document.Properties["EmailStore:Format"] = Format.ToString();
        document.Properties["EmailStore:ItemId"] = item.Id;
        document.Properties["EmailStore:FolderId"] = item.Folder.Id;
        bool isMessage = item.Kind == OutlookItemKind.Message;
        if (metadata == null) {
            // Without a description the archive member itself carries the received date and the read state.
            if (!isMessage) return;
            document.MessageMetadata.IsRead = item.Source.FileIsRead;
            document.ReceivedDate = item.Source.FileDate ?? document.ReceivedDate;
            return;
        }
        string flags = metadata.Flags;
        foreach (string tag in metadata.ReadTags(_tagsById)) {
            budget.Charge(tag);
            if (!string.IsNullOrWhiteSpace(tag) &&
                !document.MessageMetadata.Categories.Contains(tag.Trim(), StringComparer.OrdinalIgnoreCase)) document.MessageMetadata.Categories.Add(tag);
        }
        document.MessageMetadata.ModifiedDate = metadata.ChangeDate ?? document.MessageMetadata.ModifiedDate;
        document.Properties[MboxStatusFlags.FlaggedProperty] = flags.IndexOf('f') >= 0;
        if (!isMessage) return;
        document.ReceivedDate = metadata.Date ?? document.ReceivedDate;
        document.MessageMetadata.IsRead = metadata.IsRead;
        document.MessageMetadata.IsDraft = flags.IndexOf('d') >= 0;
        document.Properties[MboxStatusFlags.AnsweredProperty] = flags.IndexOf('r') >= 0;
        document.Properties[MboxStatusFlags.ForwardedProperty] = flags.IndexOf('w') >= 0;
        document.Properties[MboxStatusFlags.DeletedProperty] = flags.IndexOf('x') >= 0;
        if (flags.IndexOf('!') >= 0) document.MessageMetadata.Importance = EmailMessageImportance.High;
        else if (flags.IndexOf('?') >= 0) document.MessageMetadata.Importance = EmailMessageImportance.Low;
    }

    /// <summary>One stored invitation of a calendar item: the series or a changed occurrence.</summary>
    private sealed class Invite {
        internal Invite(EmailDocument document, EmailAttachment calendar, string text) {
            Document = document; Calendar = calendar; Text = text;
        }
        internal EmailDocument Document { get; }
        internal EmailAttachment Calendar { get; }
        internal string Text { get; }
    }

    /// <summary>The decoded text one item read may still produce.</summary>
    private sealed class DecodedBudget {
        private readonly long _maximum;
        private long _used;

        internal DecodedBudget(long maximum) => _maximum = maximum;

        /// <summary>What is left for a reader that takes a positive limit.</summary>
        internal long Remaining => Math.Max(1, _maximum - _used);

        internal void Charge(string? text) {
            if (text == null) return;
            _used += Encoding.UTF8.GetByteCount(text);
            if (_used > _maximum) throw EmailStoreLimit.Exceeded(nameof(EmailStoreReaderOptions.MaxDecodedPropertyBytesPerItem), _used, _maximum);
        }
    }

    private void Report(string code, string message, string itemId) =>
        _diagnostics.Add(new EmailStoreDiagnostic(code, message, OfficeDiagnosticSeverity.Warning, itemId));

    private void AddDiagnostics(IEnumerable<EmailDiagnostic> diagnostics, string itemId) {
        foreach (EmailDiagnostic diagnostic in diagnostics) {
            _diagnostics.Add(new EmailStoreDiagnostic(diagnostic.Code, diagnostic.Message, diagnostic.Severity,
                diagnostic.Location == null ? itemId : string.Concat(itemId, "/", diagnostic.Location),
                diagnostic.Operation, diagnostic.ByteOffset, diagnostic.LimitName, diagnostic.ActualValue, diagnostic.MaximumValue,
                diagnostic.Disposition, diagnostic.DataLossRisk, diagnostic.SuggestedAction, diagnostic.IsRetryable));
        }
    }
}
