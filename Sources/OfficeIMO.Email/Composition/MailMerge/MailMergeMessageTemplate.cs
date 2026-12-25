using System.Collections;
using OfficeIMO.Core.Internal;

namespace OfficeIMO.Email;

/// <summary>A message template that is read once and then merged with any number of records.</summary>
internal sealed class MailMergeMessageTemplate {
    // What a mail server or a mailbox recorded about the template says nothing about the messages made from it.
    private static readonly HashSet<string> SourceHeaders = new HashSet<string>(StringComparer.OrdinalIgnoreCase) {
        "Subject", "Date", "Message-ID", "Received", "X-Received", "Return-Path", "Delivered-To", "X-Original-To", "X-Envelope-To", "Envelope-To",
        "Authentication-Results", "Authentication-Results-Original", "Received-SPF", "X-Originating-IP"
    };
    private static readonly string[] SourceHeaderPrefixes = { "Resent-", "X-Google-", "X-Gm-", "X-MS-Exchange-" };
    private static readonly HashSet<ushort> SourceProperties = new HashSet<ushort> {
        0x0FF9, 0x0FFF, 0x300B, 0x65E0, 0x65E2, 0x65E3, // Record, entry, search, source and change keys.
        0x1000, 0x1009, 0x1013, 0x0E1F, 0x1016, // Bodies, which are written from the message model.
        0x007D, // Transport headers.
        0x0051, 0x0052, 0x3FD9 // Search keys of the receiving mailbox, and the text preview.
    };
    // Changes staged for these would bring back what the merge clears or writes anew.
    private static readonly HashSet<ushort> IdentityProperties = new HashSet<ushort> {
        0x1035, 0x0039, 0x0E06, 0x0E08, 0x3007, 0x3008, 0x3FFA, // Message-ID, dates, size and last modifier.
        0x003F, 0x0040, 0x0043, 0x0044, 0x0075, 0x0076, 0x0077, 0x0078 // Receiving mailbox.
    };
    private static readonly HashSet<ushort> BodyProperties = new HashSet<ushort> { 0x1000, 0x1009, 0x1013, 0x0E1F, 0x1016, 0x3FDE, 0x3FFD };
    private static readonly HashSet<ushort> SubjectProperties = new HashSet<ushort> { 0x0037, 0x003D, 0x0E1D, 0x0070 };

    private readonly EmailDocument _message;
    private readonly List<Mailbox> _recipients = new List<Mailbox>();
    private readonly List<EmailDiagnostic> _diagnostics = new List<EmailDiagnostic>();
    private IReadOnlyList<MailMergeNode>? _subject;
    private IReadOnlyList<MailMergeNode>? _text;
    private IReadOnlyList<MailMergeNode>? _html;
    private Mailbox? _from;
    private Mailbox? _sender;
    private List<Mailbox>? _readReceipt;
    private List<Mailbox>? _deliveryReceipt;
    private IReadOnlyList<MailMergeNode>?[] _attachmentNames = Array.Empty<IReadOnlyList<MailMergeNode>?>();
    private IReadOnlyList<MailMergeNode>?[] _headers = Array.Empty<IReadOnlyList<MailMergeNode>?>();

    private MailMergeMessageTemplate(EmailDocument message) => _message = message;

    internal MailMergeTemplateFindings Findings { get; } = new MailMergeTemplateFindings();

    internal static MailMergeMessageTemplate Create(EmailDocument template) {
        var result = new MailMergeMessageTemplate(template.CreateMessageCopy());
        result.Read(template.Protection.IsProtected);
        return result;
    }

    private void Read(bool isProtected) {
        if (isProtected) {
            Findings.Add(EmailMailMergeTemplateIssueKind.UnsupportedMessage, null, string.Empty,
                "A signed or encrypted message cannot be a mail merge template. Use the message as it was before it was protected.");
            return;
        }
        if (_message.OutlookItemKind != OutlookItemKind.Message) {
            Findings.Add(EmailMailMergeTemplateIssueKind.UnsupportedMessage, null, string.Empty,
                "A mail merge template must be an email message, not an Outlook item of kind " + _message.OutlookItemKind + ".");
            return;
        }

        _subject = ReadText(_message.Subject, EmailMailMergePart.Subject);
        ReadAddresses();
        _text = MailMergeTextTemplate.Parse(_message.Body.Text, EmailMailMergePart.TextBody, Findings, ownLineMarkers: true);
        if (_text != null) Findings.AddNames(_text, EmailMailMergePart.TextBody);
        _html = MailMergeHtmlTemplate.Parse(_message.Body.Html, Findings);
        if (_html != null) Findings.AddNames(_html, EmailMailMergePart.HtmlBody);
        ReadRichText();
        _attachmentNames = _message.Attachments.Select(attachment => ReadText(attachment.FileName, EmailMailMergePart.AttachmentName)).ToArray();
        RemoveSourceState();
        ReadHeaders();
    }

    private IReadOnlyList<MailMergeNode>? ReadText(string? source, EmailMailMergePart part) {
        IReadOnlyList<MailMergeNode>? nodes = MailMergeTextTemplate.Parse(source, part, Findings);
        if (nodes != null) Findings.AddNames(nodes, part);
        return nodes;
    }

    private void ReadRichText() {
        string? rtf = _message.Body.Rtf;
        if (rtf == null) return;
        if (_message.Body.Text == null && _message.Body.Html == null) {
            if (rtf.IndexOf(@"\{\{", StringComparison.Ordinal) >= 0) {
                Findings.Add(EmailMailMergeTemplateIssueKind.RichTextBody, null, string.Empty,
                    "The template has only a rich-text body, which cannot be merged. Save it with an HTML or plain-text body.");
            }
            return;
        }
        if (_text == null && _html == null && rtf.IndexOf(@"\{\{", StringComparison.Ordinal) < 0) return;
        // The rich text still shows the fields, and Outlook would prefer it over the merged body.
        _message.Body.Rtf = null;
        if (_message.Body.Html != null) return;
        const string message = "The rich-text body of the template was left out, so its formatting is lost. Save the template with an HTML body to keep it.";
        Findings.Add(EmailMailMergeTemplateIssueKind.RichTextBody, null, string.Empty, message, preventsMerge: false);
        _diagnostics.Add(new EmailDiagnostic("EMAIL_MAIL_MERGE_RICH_TEXT_REMOVED", message, OfficeDiagnosticSeverity.Warning, "body/rtf",
            OfficeConversionLossKind.Omission));
    }

    /// <summary>Removes the identity, delivery record and cached values that belong to the template itself.</summary>
    private void RemoveSourceState() {
        _message.MessageId = null;
        _message.ReceivedBy = null;
        _message.ReceivedRepresenting = null;
        _message.ReceivedDate = null;
        EmailMessageMetadata metadata = _message.MessageMetadata;
        metadata.DeclaredSize = null;
        metadata.CreatedDate = null;
        metadata.ModifiedDate = null;
        metadata.LastModifierName = null;
        bool newThread = string.IsNullOrWhiteSpace(metadata.InReplyToId) && string.IsNullOrWhiteSpace(metadata.InternetReferences);
        if (newThread) {
            metadata.ConversationIndex = null;
            metadata.ConversationId = null;
        }
        if (_subject != null) {
            metadata.SubjectPrefix = null;
            metadata.NormalizedSubject = null;
            metadata.ConversationTopic = null;
        }
        _message.HeaderList.RemoveAll(header => SourceHeaders.Contains(header.Name) ||
            SourceHeaderPrefixes.Any(prefix => header.Name.StartsWith(prefix, StringComparison.OrdinalIgnoreCase)) || EmailTransportIntegrity.IsSignatureChain(header.Name) ||
            EmailTransportIntegrity.IsPayloadDependent(header.Name) ||
            newThread && header.Name.Equals("Thread-Index", StringComparison.OrdinalIgnoreCase) ||
            _subject != null && header.Name.Equals("Thread-Topic", StringComparison.OrdinalIgnoreCase));
        _message.MapiPropertyList.RemoveAll(property => property.Name == null &&
            (SourceProperties.Contains(property.PropertyId) || _subject != null && SubjectProperties.Contains(property.PropertyId)));
        // The bag describes the file the template came from. Only signs that its content is incomplete still matter.
        foreach (string name in _message.Properties.Keys.Where(name => name is not ("Emlx:IsPartial" or "Olm:ProjectionIssues")).ToArray())
            _message.Properties.Remove(name);
        bool bodyMerged = _text != null || _html != null;
        _message.MapiWritePatch.RemoveSets(id => IdentityProperties.Contains(id) ||
            (BodyProperties.Contains(id) ? bodyMerged : SourceProperties.Contains(id)) ||
            _subject != null && SubjectProperties.Contains(id) || newThread && id is 0x0071 or 0x3013);
        UseUnicodeCodePage();
    }

    // Merged values can hold characters that the template's own code page does not have.
    private void UseUnicodeCodePage() {
        if (_text != null) _message.Body.TextCharset = "utf-8";
        if (_html != null) _message.Body.HtmlCharset = "utf-8";
        if (_message.OutlookCodePage is null or 65001) return;
        _message.OutlookCodePage = 65001;
        foreach (MapiProperty property in _message.MapiPropertyList
            .Concat(_message.RecipientList.SelectMany(recipient => recipient.MapiPropertyList))
            .Concat(_message.AttachmentList.SelectMany(attachment => attachment.MapiPropertyList))) {
            if (property.PropertyType is MapiPropertyType.String8 or MapiPropertyType.MultipleString8 && property.Value != null) property.RawData = null;
        }
    }

    private void ReadHeaders() {
        _headers = new IReadOnlyList<MailMergeNode>?[_message.Headers.Count];
        for (int index = 0; index < _headers.Length; index++) {
            EmailHeader header = _message.Headers[index];
            if (header.Value.IndexOf("{{", StringComparison.Ordinal) < 0) continue;
            if (!MimeWriter.IsManagedHeader(header.Name)) {
                _headers[index] = ReadText(header.Value, EmailMailMergePart.Header);
            } else if (!MimeWriter.IsAddressHeader(header.Name) && !IsReplacedReceipt(header.Name) && HasField(header.Value)) {
                Findings.Add(EmailMailMergeTemplateIssueKind.UnsupportedLocation, EmailMailMergePart.Header, header.Name,
                    "The '" + header.Name + "' header cannot hold merge fields.");
            }
        }
        if (_message.MessageMetadata.Categories.Any(HasField) && !_message.Headers.Any(header => header.Name.Equals("Keywords", StringComparison.OrdinalIgnoreCase))) {
            Findings.Add(EmailMailMergeTemplateIssueKind.UnsupportedLocation, EmailMailMergePart.Header, "Keywords",
                "Categories cannot hold merge fields.");
        }
    }

    private static bool HasField(string text) => MailMergeMarkerSpan.Find(text).Any(span => span.Marker != null);

    // The message model holds the receipt addresses, and the original header is not written again.
    private bool IsReplacedReceipt(string name) =>
        name.Equals("Disposition-Notification-To", StringComparison.OrdinalIgnoreCase) && _message.MessageMetadata.ReadReceiptDestination != null ||
        name.Equals("Return-Receipt-To", StringComparison.OrdinalIgnoreCase) && _message.MessageMetadata.DeliveryReceiptDestination != null;

    // ----- Addresses -----

    private void ReadAddresses() {
        _from = ReadOriginator("From", _message.From);
        _sender = ReadOriginator("Sender", _message.Sender);
        var kinds = new[] {
            (Kind: EmailRecipientKind.To, Header: "To"), (Kind: EmailRecipientKind.Cc, Header: "Cc"),
            (Kind: EmailRecipientKind.Bcc, Header: "Bcc"), (Kind: EmailRecipientKind.ReplyTo, Header: "Reply-To")
        };
        var fromHeader = new Dictionary<EmailRecipientKind, List<Mailbox>>();
        foreach ((EmailRecipientKind kind, string header) in kinds) {
            List<Mailbox>? mailboxes = ReadMailboxHeader(header, _message.Recipients.Where(item => item.Kind == kind).Select(item => item.Address));
            if (mailboxes == null) continue;
            foreach (Mailbox mailbox in mailboxes) mailbox.Kind = kind;
            fromHeader.Add(kind, mailboxes);
        }
        foreach (EmailRecipient recipient in _message.Recipients) {
            if (fromHeader.TryGetValue(recipient.Kind, out List<Mailbox>? mailboxes)) {
                // They take the place of the first recipient of their kind.
                _recipients.AddRange(mailboxes);
                mailboxes.Clear();
                continue;
            }
            Mailbox? mailbox = ReadMailbox(recipient.Address);
            _recipients.Add(mailbox ?? new Mailbox(recipient));
            if (mailbox != null) mailbox.Kind = recipient.Kind;
        }
        foreach ((EmailRecipientKind kind, _) in kinds) {
            if (fromHeader.TryGetValue(kind, out List<Mailbox>? mailboxes)) _recipients.AddRange(mailboxes);
        }
        // The model now holds every recipient of a kind that has fields, so the original header must not add to it.
        foreach ((EmailRecipientKind kind, string header) in kinds) {
            if (_recipients.Any(item => item.Kind == kind && item.Static == null)) RemoveAddressHeader(header);
        }
        if (_from != null) RemoveAddressHeader("From");
        if (_sender != null) RemoveAddressHeader("Sender");
        _readReceipt = ReadReceipt("Disposition-Notification-To", _message.MessageMetadata.ReadReceiptDestination);
        _deliveryReceipt = ReadReceipt("Return-Receipt-To", _message.MessageMetadata.DeliveryReceiptDestination);
        // Outlook also keeps addresses in binary properties that are not written from the message model.
        bool replyTo = _recipients.Any(item => item.Kind == EmailRecipientKind.ReplyTo && item.Static == null);
        _message.MapiPropertyList.RemoveAll(property => property.Name == null && property.PropertyId switch {
            0x004F => replyTo,
            0x0041 or 0x003B => _from != null,
            0x0C1D => _from != null || _sender != null,
            _ => false
        });
        // Changes staged for a merged address would bring back the one of the template.
        var merged = new HashSet<EmailRecipientKind>(_recipients.Where(item => item.Static == null).Select(item => item.Kind));
        _message.MapiWritePatch.RemoveSets(id => id switch {
            0x0E04 => merged.Contains(EmailRecipientKind.To),
            0x0E03 => merged.Contains(EmailRecipientKind.Cc),
            0x0E02 => merged.Contains(EmailRecipientKind.Bcc),
            0x004F or 0x0050 => replyTo,
            0x003B or 0x0041 or 0x0042 or 0x0064 or 0x0065 or 0x5D02 => _from != null,
            0x0C19 or 0x0C1A or 0x0C1D or 0x0C1E or 0x0C1F or 0x5D01 => _from != null || _sender != null,
            _ => false
        });
    }

    private List<Mailbox>? ReadReceipt(string header, string? destination) {
        if (destination == null || destination.IndexOf("{{", StringComparison.Ordinal) < 0) return null;
        RemoveAddressHeader(header);
        return SplitMailboxes(destination).Select(ReadMailboxText).ToList();
    }

    private void RemoveAddressHeader(string name) {
        _message.HeaderList.RemoveAll(header => header.Name.Equals(name, StringComparison.OrdinalIgnoreCase));
        _message.MimeRegenerationLosses?.RemoveAll(loss => loss.Location.Equals("headers/" + name, StringComparison.OrdinalIgnoreCase));
    }

    private Mailbox? ReadOriginator(string header, EmailAddress? address) =>
        ReadMailboxHeader(header, address == null ? Array.Empty<EmailAddress>() : new[] { address })?.FirstOrDefault() ??
        (address == null ? null : ReadMailbox(address));

    /// <summary>
    /// Reads the mailboxes of an address header that has fields. Braces are not address syntax, so the message model can
    /// miss some of them. Returns null when the header has no fields or when the caller has changed the addresses since.
    /// </summary>
    private List<Mailbox>? ReadMailboxHeader(string name, IEnumerable<EmailAddress> current) {
        string raw = string.Join(", ", MimeHeaderParser.GetRawValues(_message.Headers, name));
        if (raw.IndexOf("{{", StringComparison.Ordinal) < 0) return null;
        // The same reading that filled the model when the message was loaded.
        var ignored = new List<EmailDiagnostic>();
        IEnumerable<EmailAddress?> parsed = name is "From" or "Sender"
            ? new EmailAddress?[] { MimeAddressParser.ParseFirst(raw, ignored, name) }
            : MimeAddressParser.ParseMany(raw, ignored, name).Cast<EmailAddress?>();
        if (!parsed.OfType<EmailAddress>().Select(Describe).SequenceEqual(current.Select(Describe))) return null;
        return SplitMailboxes(raw).Select(ReadMailboxText).ToList();

        static string Describe(EmailAddress address) => address.Address + "\n" + address.DisplayName;
    }

    private Mailbox? ReadMailbox(EmailAddress address) {
        bool inAddress = address.Address?.IndexOf("{{", StringComparison.Ordinal) >= 0;
        bool inName = address.DisplayName?.IndexOf("{{", StringComparison.Ordinal) >= 0;
        if (!inAddress && !inName) return null;
        // Outlook keeps a recipient that it could not resolve, such as a field, only as a display name.
        return string.IsNullOrWhiteSpace(address.Address) ? ReadMailboxText(address.DisplayName!) : CreateMailbox(address.Address!, address.DisplayName);
    }

    private Mailbox ReadMailboxText(string text) {
        int open = FindOutside(text, "<");
        if (open < 0) return CreateMailbox(text.Trim(), null);
        int close = text.LastIndexOf('>');
        string address = text.Substring(open + 1, (close > open ? close : text.Length) - open - 1).Trim();
        string display = text.Substring(0, open).Trim();
        if (display.Length > 1 && display[0] == '"' && display[display.Length - 1] == '"')
            display = display.Substring(1, display.Length - 2).Replace("\\\"", "\"").Replace("\\\\", "\\");
        return CreateMailbox(address, MimeTextCodec.DecodeHeader(display, new List<EmailDiagnostic>(), "address"));
    }

    private Mailbox CreateMailbox(string address, string? displayName) => new Mailbox(address,
        ReadText(address, EmailMailMergePart.Address), displayName, ReadText(displayName, EmailMailMergePart.Address));

    private static IEnumerable<string> SplitMailboxes(string value) {
        int start = 0;
        while (start < value.Length) {
            int separator = FindOutside(value, ",;", start);
            if (separator < 0) separator = value.Length;
            string item = value.Substring(start, separator - start).Trim();
            if (item.Length > 0) yield return item;
            start = separator + 1;
        }
    }

    /// <summary>Finds a character outside fields, quoted names and, for separators, angle brackets.</summary>
    private static int FindOutside(string value, string characters, int start = 0) {
        bool quoted = false, angle = false;
        for (int index = start; index < value.Length; index++) {
            char character = value[index];
            if (character == '{' && index + 1 < value.Length && value[index + 1] == '{') {
                int close = value.IndexOf("}}", index, StringComparison.Ordinal);
                if (close > 0) index = close + 1;
            } else if (character == '\\' && quoted) {
                index++;
            } else if (character == '"') {
                quoted = !quoted;
            } else if (!quoted && !angle && characters.IndexOf(character) >= 0) {
                return index;
            } else if (!quoted && character is '<' or '>') {
                angle = character == '<';
            }
        }
        return -1;
    }

    // ----- Merge -----

    internal EmailMailMergeResult Merge(int index, EmailMailMergeRecord? record, EmailMailMergeOptions options, CancellationToken cancellationToken) {
        var fields = new List<EmailMailMergeFieldResult>();
        var diagnostics = new List<EmailDiagnostic>(_diagnostics);
        string[] unused = record == null ? Array.Empty<string>() : record.Values.Keys.Where(name => !Findings.Uses(name))
            .OrderBy(name => name, StringComparer.OrdinalIgnoreCase).ToArray();
        EmailDocument? document = null;
        Exception? error = null;
        try {
            if (record == null) throw new ArgumentException("The record is null.");
            using var renderer = new MailMergeRenderer(options, record, fields, diagnostics, cancellationToken);
            document = CreateMessage(renderer, record, options);
        } catch (Exception exception) when (exception is not OperationCanceledException and not OutOfMemoryException) {
            // The failure belongs to this record. Its result carries it, and the next record is merged as usual.
            document = null;
            error = exception;
        }
        return new EmailMailMergeResult(index, record, document, fields, unused, diagnostics, error);
    }

    private EmailDocument CreateMessage(MailMergeRenderer renderer, EmailMailMergeRecord record, EmailMailMergeOptions options) {
        EmailDocument message = _message.CreateMessageCopy();
        message.Date = options.Date ?? DateTimeOffset.UtcNow;
        if (_subject != null) message.Subject = renderer.Render(_subject, MailMergeContext.SingleLine, EmailMailMergePart.Subject).Trim();
        if (_from != null) message.From = MergeMailbox(_from, renderer).SingleOrDefault();
        if (_sender != null) message.Sender = MergeMailbox(_sender, renderer).SingleOrDefault();
        MergeRecipients(message, renderer);
        EmailMessageMetadata metadata = message.MessageMetadata;
        if (_readReceipt != null) {
            metadata.ReadReceiptDestination = MergeReceipt("Disposition-Notification-To", _readReceipt, message, renderer);
            metadata.ReadReceiptRequested &= metadata.ReadReceiptDestination != null;
        }
        if (_deliveryReceipt != null) {
            metadata.DeliveryReceiptDestination = MergeReceipt("Return-Receipt-To", _deliveryReceipt, message, renderer);
            metadata.DeliveryReceiptRequested &= metadata.DeliveryReceiptDestination != null;
        }
        if (_text != null) message.Body.Text = renderer.Render(_text, MailMergeContext.Text, EmailMailMergePart.TextBody);
        if (_html != null) message.Body.Html = renderer.Render(_html, MailMergeContext.Html, EmailMailMergePart.HtmlBody);
        for (int index = 0; index < _attachmentNames.Length; index++) {
            if (_attachmentNames[index] == null) continue;
            string name = renderer.Render(_attachmentNames[index]!, MailMergeContext.FileName, EmailMailMergePart.AttachmentName).Trim();
            if (name.Length == 0) throw new InvalidDataException("The merged name of an attachment is empty.");
            EmailAttachment attachment = message.Attachments[index];
            attachment.FileName = name;
            attachment.MimeHeaders.Clear();
            attachment.PreserveMimeHeadersOnWrite = false;
        }
        for (int index = _headers.Length - 1; index >= 0; index--) {
            if (_headers[index] == null) continue;
            string value = renderer.Render(_headers[index]!, MailMergeContext.HeaderValue, EmailMailMergePart.Header).Trim();
            if (value.Length == 0) {
                message.HeaderList.RemoveAt(index);
                continue;
            }
            message.Headers[index].Value = value;
            // A plain value is written as it is. Links in a header must not become encoded words when they are long.
            message.Headers[index].RawValue = value.All(character => character is >= ' ' and <= '~') ? value : null;
        }
        foreach (EmailAttachment attachment in record.CreateAttachments()) message.AddAttachment(attachment);
        return message;
    }

    /// <summary>Returns null when every address is optional and empty, so no receipt is requested.</summary>
    private static string? MergeReceipt(string header, List<Mailbox> mailboxes, EmailDocument message, MailMergeRenderer renderer) {
        string text = string.Join(", ", mailboxes.SelectMany(mailbox => MergeMailbox(mailbox, renderer)).Select(MimeWriter.FormatAddress)).Replace("\r\n ", " ");
        if (text.Length == 0) return null;
        // Outlook files keep these addresses only in the transport headers.
        message.HeaderList.Add(new EmailHeader(header, text, text));
        return text;
    }

    private void MergeRecipients(EmailDocument message, MailMergeRenderer renderer) {
        if (_recipients.All(recipient => recipient.Static != null)) return;
        message.RecipientList.Clear();
        foreach (Mailbox recipient in _recipients) {
            if (recipient.Static != null) {
                EmailRecipient copy = EmailDocument.CopyRecipient(recipient.Static);
                copy.MapiRowId = null;
                message.RecipientList.Add(copy);
                continue;
            }
            foreach (EmailAddress address in MergeMailbox(recipient, renderer)) message.RecipientList.Add(new EmailRecipient(recipient.Kind, address));
        }
    }

    /// <summary>
    /// Returns the merged mailbox, or nothing when an optional field is empty. Only a list value, which the caller builds on
    /// purpose, can give more than one.
    /// </summary>
    private static List<EmailAddress> MergeMailbox(Mailbox mailbox, MailMergeRenderer renderer) {
        var addresses = new List<EmailAddress>();
        if (mailbox.AddressNodes is { Count: 1 } single && single[0] is MailMergeField field && field.Marker.Format == null &&
            renderer.TryResolve(field.Marker.Name, out object? value)) {
            if (value is EmailAddress address) {
                AddAddress(address.Address, mailbox.DisplayName == null ? address.DisplayName : RenderName());
                renderer.AddMerged(field.Marker.Name, address.Address);
                return addresses;
            }
            if (OfficeTemplateScope.TryGetEnumerable(value, out _) && value is not IDictionary) {
                string? displayName = mailbox.DisplayName == null ? null : RenderName();
                foreach (object? item in renderer.ReadRows(field.Marker.Name, value!)) {
                    if (item is EmailAddress listed) AddAddress(listed.Address, mailbox.DisplayName == null ? listed.DisplayName : displayName);
                    else AddAddress(item as string, displayName);
                }
                renderer.AddMerged(field.Marker.Name, string.Join(", ", addresses.Select(item => item.Address)));
                return addresses;
            }
        }
        string text = mailbox.AddressNodes == null ? mailbox.Address!
            : renderer.Render(mailbox.AddressNodes, MailMergeContext.Address, EmailMailMergePart.Address).Trim();
        if (text.Length == 0 && mailbox.IsOptional) return addresses;
        AddAddress(text, RenderName());
        return addresses;

        string? RenderName() {
            string? name = mailbox.DisplayNodes == null ? mailbox.DisplayName
                : renderer.Render(mailbox.DisplayNodes, MailMergeContext.SingleLine, EmailMailMergePart.Address).Trim();
            return string.IsNullOrEmpty(name) ? null : name;
        }

        void AddAddress(string? text, string? displayName) {
            string? normalized = text == null || text.IndexOfAny(new[] { ',', ';', '<', '>', '\r', '\n' }) >= 0 ? null : EmailSmtpAddress.NormalizeValue(text);
            if (normalized == null) {
                throw new InvalidDataException(string.IsNullOrWhiteSpace(text)
                    ? "The address '" + mailbox.Address + "' is empty in this record. Write '{{Name|}}' to leave out an optional recipient."
                    : "'" + text + "' is not one valid email address.");
            }
            addresses.Add(new EmailAddress(normalized, displayName == null ? null : renderer.KeepAsText(renderer.ToSingleLine(displayName))) { AddressType = "SMTP" });
        }
    }

    private sealed class Mailbox {
        internal Mailbox(EmailRecipient recipient) {
            Static = recipient;
            Kind = recipient.Kind;
        }

        internal Mailbox(string address, IReadOnlyList<MailMergeNode>? addressNodes, string? displayName, IReadOnlyList<MailMergeNode>? displayNodes) {
            Address = address;
            AddressNodes = addressNodes;
            DisplayName = string.IsNullOrWhiteSpace(displayName) ? null : displayName;
            DisplayNodes = displayNodes;
        }

        internal EmailRecipientKind Kind { get; set; }
        /// <summary>A recipient without fields.</summary>
        internal EmailRecipient? Static { get; }
        internal string? Address { get; }
        internal IReadOnlyList<MailMergeNode>? AddressNodes { get; }
        internal string? DisplayName { get; }
        internal IReadOnlyList<MailMergeNode>? DisplayNodes { get; }
        /// <summary>Whether the template says what to write for an empty address, or puts it in a section.</summary>
        internal bool IsOptional => AddressNodes != null && AddressNodes.All(node =>
            node is MailMergeSection || node is MailMergeField { Marker.Fallback: not null });
    }
}
