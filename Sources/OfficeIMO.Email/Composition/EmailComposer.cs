namespace OfficeIMO.Email;

/// <summary>Creates new reply, forward and meeting drafts over the format-neutral email model.</summary>
internal static partial class EmailComposer {
    /// <summary>Replies to Reply-To recipients, or From when Reply-To is absent. Own addresses are excluded.</summary>
    public static EmailCompositionResult Reply(EmailDocument original, EmailAddress from, string text,
        EmailCompositionOptions? options = null) => Compose(original, from, text, false, false, options);

    /// <summary>Replies to the reply target and original To/Cc recipients, excluding own addresses and duplicates.</summary>
    public static EmailCompositionResult ReplyAll(EmailDocument original, EmailAddress from, string text,
        EmailCompositionOptions? options = null) => Compose(original, from, text, true, false, options);

    /// <summary>Creates a quoted forward without recipients. Add them before saving, and set
    /// <see cref="EmailCompositionOptions.IncludeAttachments"/> to take the original attachments along.</summary>
    public static EmailCompositionResult Forward(EmailDocument original, EmailAddress from, string text,
        EmailCompositionOptions? options = null) => Compose(original, from, text, false, true, options);

    private static EmailCompositionResult Compose(EmailDocument original, EmailAddress from, string text,
        bool replyAll, bool forward, EmailCompositionOptions? options) {
        ArgumentNullException.ThrowIfNull(original);
        ArgumentNullException.ThrowIfNull(from);
        ArgumentNullException.ThrowIfNull(text);
        var effective = options ?? new EmailCompositionOptions();
        if (effective.MaxQuoteCharacters < 0) throw new ArgumentOutOfRangeException(nameof(options), "MaxQuoteCharacters must be non-negative.");
        if (effective.MaxReferences < 1 || effective.MaxReferences > 1000) throw new ArgumentOutOfRangeException(nameof(options), "MaxReferences must be from 1 to 1000.");
        if (!Enum.IsDefined(typeof(EmailQuoteHeader), effective.QuoteHeader)) throw new ArgumentOutOfRangeException(nameof(options), "QuoteHeader is not a known value.");
        if (effective.Wording == null) throw new ArgumentException("Wording must not be null.", nameof(options));
        effective.Wording.Validate(nameof(options));
        string? sender = Smtp(from);
        if (sender == null) throw new ArgumentException("A usable SMTP sender is required.", nameof(from));
        var diagnostics = new List<EmailDiagnostic>();
        string prefix = (forward ? effective.Wording.ForwardPrefix : effective.Wording.ReplyPrefix).Trim();
        string subject = EmailSubjectPrefix.Remove(original.Subject ?? string.Empty, effective.Wording.ReplyPrefix, effective.Wording.ForwardPrefix);
        if (prefix.Length > 0) prefix += " ";
        var draft = new EmailDocument {
            Format = EmailFileFormat.Eml, From = CopyAddress(from, sender), Date = effective.Date ?? DateTimeOffset.UtcNow,
            Subject = prefix + subject
        };
        draft.MessageMetadata.IsDraft = true;
        draft.Body.TextCharset = "utf-8";
        draft.Body.Text = text;
        if (!forward) {
            var own = new HashSet<string>(StringComparer.OrdinalIgnoreCase) { sender };
            foreach (string address in effective.OwnAddresses) {
                string? normalized = Smtp(new EmailAddress(address));
                if (normalized == null) throw new ArgumentException("OwnAddresses must contain usable SMTP addresses.", nameof(options));
                own.Add(normalized);
            }
            var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            EmailAddress[] followUp = replyAll ? GetFollowUpAddresses(original).Where(address => !own.Contains(Smtp(address)!)).ToArray() : Array.Empty<EmailAddress>();
            EmailAddress?[] replyTargets = original.Recipients.Where(item => item.Kind == EmailRecipientKind.ReplyTo).Select(item => item.Address).DefaultIfEmpty(original.From).ToArray();
            if (followUp.Length > 0) {
                foreach (EmailAddress address in followUp) Add(address, EmailRecipientKind.To);
                diagnostics.Add(new EmailDiagnostic("EMAIL_COMPOSITION_FOLLOWUP_ADDRESSES_USED",
                    "The message came through a mailing list and names in Mail-Followup-To who gets an answer to all, so the reply goes there instead of to its other recipients.",
                    OfficeDiagnosticSeverity.Information, "recipients"));
            } else {
                foreach (EmailAddress? target in replyTargets) Add(target, EmailRecipientKind.To);
            }
            // An answer to a message of one's own goes on to the people who got it. The author decides that: somebody else can also
            // ask for answers to one's own address, and that is no reason to write to the other people.
            bool isOwnMessage = !replyAll && draft.Recipients.Count == 0 && replyTargets.Append(original.From).All(IsOwn) &&
                MimeAddressParser.RetainedAuthors(MimeHeaderParser.GetRawValue(original.Headers, "From"), original.From, new List<EmailDiagnostic>(), "From").Skip(1).All(IsOwn);
            if (replyAll && followUp.Length == 0 || isOwnMessage) {
                foreach (EmailRecipient recipient in original.Recipients.Where(item => item.Kind == EmailRecipientKind.To)) Add(recipient.Address, EmailRecipientKind.To);
                if (replyAll) foreach (EmailRecipient recipient in original.Recipients.Where(item => item.Kind == EmailRecipientKind.Cc)) Add(recipient.Address, EmailRecipientKind.Cc);
            }
            if (draft.Recipients.Count == 0) diagnostics.Add(new EmailDiagnostic("EMAIL_COMPOSITION_NO_RECIPIENTS", "No external SMTP reply recipients were resolved."));
            ApplyThreading(original, draft, effective.MaxReferences, diagnostics);
            ApplyConversation(original, draft);

            bool IsOwn(EmailAddress? address) => Smtp(address) is { } value && own.Contains(value);

            void Add(EmailAddress? address, EmailRecipientKind kind) {
                string? normalized = Smtp(address);
                if (normalized == null) {
                    diagnostics.Add(new EmailDiagnostic("EMAIL_COMPOSITION_UNRESOLVED_ADDRESS", "A reply address is missing or requires external address resolution."));
                } else if (!own.Contains(normalized) && seen.Add(normalized)) draft.RecipientList.Add(new EmailRecipient(kind, CopyAddress(address!, normalized)));
            }
        }
        if (effective.QuoteOriginal) {
            string? quote = original.Body.Text;
            if (quote == null) diagnostics.Add(new EmailDiagnostic("EMAIL_COMPOSITION_PLAIN_BODY_UNAVAILABLE", "No plain-text body is available for quotation; use the HTML bridge or supply an explicit projection."));
            else {
                if (effective.MaxQuoteCharacters > 0 && original.Body.UndecodedText != null) diagnostics.Add(MimeUndecodedBody.CreateCopiedDiagnostic("text"));
                if (quote.Length > effective.MaxQuoteCharacters) {
                    int end = effective.MaxQuoteCharacters;
                    if (end > 0 && char.IsHighSurrogate(quote[end - 1]) && char.IsLowSurrogate(quote[end])) end--;
                    quote = quote.Substring(0, end);
                    diagnostics.Add(new EmailDiagnostic("EMAIL_COMPOSITION_QUOTE_TRUNCATED", "The original quotation reached MaxQuoteCharacters."));
                }
                draft.Body.Text += FormatQuote(EmailQuoteIntroduction.Create(original, forward, effective), quote.Replace("\r\n", "\n").Replace('\r', '\n'));
            }
        }
        if (forward && effective.IncludeAttachments) CopyAttachments(original, draft, diagnostics);
        return new EmailCompositionResult(draft, diagnostics.AsReadOnly());
    }

    /// <summary>Formats what follows the text of a draft: who wrote the original, and its lines marked as a quotation.</summary>
    internal static string FormatQuote(EmailQuoteIntroduction introduction, string quote) => string.Concat("\r\n\r\n",
        introduction.IsEmpty ? string.Empty : introduction.ToText() + "\r\n", string.Join("\r\n", quote.Split('\n').Select(line => "> " + line)));

    /// <summary>
    /// Gets who an answer to all is for when a mailing list message says it. The field has no standard, and only lists use it. In
    /// other mail it would leave people out without a reason.
    /// </summary>
    private static EmailAddress[] GetFollowUpAddresses(EmailDocument original) =>
        MimeHeaderParser.GetValue(original.Headers, "List-Post") == null && MimeHeaderParser.GetValue(original.Headers, "List-Id") == null || MimeHeaderParser.GetRawValue(original.Headers, "Mail-Followup-To") is not { } value
            ? Array.Empty<EmailAddress>() : MimeAddressParser.ParseMany(value).Where(address => Smtp(address) != null).ToArray();

    private static void CopyAttachments(EmailDocument original, EmailDocument draft, List<EmailDiagnostic> diagnostics) {
        for (int index = 0; index < original.Attachments.Count; index++) {
            EmailAttachment attachment = original.Attachments[index];
            string location = "attachments/" + index.ToString(CultureInfo.InvariantCulture);
            if (attachment.IsDetachedSignature) {
                diagnostics.Add(new EmailDiagnostic("EMAIL_COMPOSITION_SIGNATURE_OMITTED", "The signature of the original message does not apply to the forward and was left out.", OfficeDiagnosticSeverity.Information, location));
                continue;
            }
            // Outlook also hides inline pictures; those belong to the message.
            if (attachment.IsHidden && !attachment.IsInline) {
                diagnostics.Add(new EmailDiagnostic("EMAIL_COMPOSITION_ATTACHMENT_OMITTED", "An attachment that Outlook hides was not copied.", location: location));
                continue;
            }
            if (attachment.EmbeddedDocument == null && attachment.Content == null && attachment.ContentSource == null) {
                diagnostics.Add(new EmailDiagnostic("EMAIL_COMPOSITION_ATTACHMENT_OMITTED", "The attachment has no readable content and was not copied. Linked paths are never opened.", location: location));
                continue;
            }
            if (attachment.HasUndecodedContent) diagnostics.Add(new EmailDiagnostic("EMAIL_ATTACHMENT_CONTENT_NOT_DECODED",
                "The attachment could not be decoded when the message was read, so its encoded source was copied as its content.", location: location));
            var copy = new EmailAttachment {
                FileName = attachment.FileName ?? (attachment.IsProjectedSemanticContent
                    ? string.Equals(attachment.ContentType, "text/calendar", StringComparison.OrdinalIgnoreCase) ? "invite.ics" : "contact.vcf"
                    : attachment.EmbeddedDocument != null ? "message.eml" : null),
                ContentType = attachment.ContentType,
                Content = attachment.Content,
                ContentSource = attachment.ContentSource,
                Length = attachment.Length,
                EmbeddedDocument = attachment.EmbeddedDocument
            };
            foreach (KeyValuePair<string, string> parameter in attachment.ContentTypeParameters) copy.ContentTypeParameters[parameter.Key] = parameter.Value;
            copy.KeepOriginalMessage(attachment);
            draft.AttachmentList.Add(copy);
        }
    }

    private static EmailAddress CopyAddress(EmailAddress address, string smtp) => new EmailAddress(smtp, address.DisplayName) { AddressType = "SMTP" };

    private static string? Smtp(EmailAddress? address) => EmailSmtpAddress.Normalize(address);
}
