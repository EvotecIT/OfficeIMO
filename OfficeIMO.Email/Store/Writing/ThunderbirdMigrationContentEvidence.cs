using OfficeIMO.Email;

namespace OfficeIMO.Email.Store;

internal sealed class ThunderbirdMigrationContentEvidence {
    private const int TextBody = 1;
    private const int HtmlBody = 2;

    private ThunderbirdMigrationContentEvidence(int attachmentCount, string digest, int? bodyFields) {
        AttachmentCount = attachmentCount;
        Digest = digest;
        BodyFields = bodyFields;
    }

    internal int AttachmentCount { get; }
    internal string Digest { get; }
    internal int? BodyFields { get; }

    internal static ThunderbirdMigrationContentEvidence ReadSource(EmailDocument document, CancellationToken cancellationToken) {
        int bodyFields = (document.Body.Text == null ? 0 : TextBody) | (document.Body.Html == null ? 0 : HtmlBody);
        return Read(document, bodyFields, document.ReceivedDate, source: true, cancellationToken);
    }

    internal static ThunderbirdMigrationContentEvidence ReadReopened(EmailDocument document, int? bodyFields,
        DateTimeOffset? sourceReceivedDate, CancellationToken cancellationToken) =>
        Read(document, bodyFields, sourceReceivedDate, source: false, cancellationToken);

    internal static int ParseBodyFields(string value) {
        int fields = ThunderbirdMigrationJournal.ParseCount(value);
        return fields <= (TextBody | HtmlBody) ? fields :
            throw new InvalidDataException("The mailbox manifest body evidence mask is invalid.");
    }

    private static ThunderbirdMigrationContentEvidence Read(EmailDocument document, int? bodyFields,
        DateTimeOffset? sourceReceivedDate, bool source, CancellationToken cancellationToken) {
        var payloads = new List<string>();
        foreach (EmailAttachment attachment in document.Attachments) {
            cancellationToken.ThrowIfCancellationRequested();
            if (attachment.EmbeddedDocument != null || attachment.IsProjectedSemanticContent ||
                attachment.IsMimeBodyPart || attachment.Content == null && attachment.ContentSource == null) continue;
            using Stream payload = attachment.OpenContentStream();
            byte[] fingerprint = EmailSemanticValueDigest.ComputeStream(payload, key: null,
                EmailReaderOptions.Default.MaxAttachmentBytes, cancellationToken, out _);
            payloads.Add(EmailHashing.ToHexLower(fingerprint));
        }
        // MIME reorders inline resources relative to ordinary attachments. Preserve multiplicity without
        // making that serialization order part of the comparable by-value payload contract.
        payloads.Sort(StringComparer.Ordinal);
        EmailDocument envelope = document;
        if (bodyFields.HasValue && !source) {
            // Calendar and contact projection can synthesize or change fields after MIME headers are parsed.
            envelope = new EmailDocument();
            MimeParser.PopulateEnvelope(envelope, document.Headers.ToArray(), new List<EmailDiagnostic>(), "message");
        }
        using var digest = new EmailSemanticHashWriter(key: null);
        digest.WriteString(bodyFields.HasValue ? "thunderbird-portable-message-v2" : "thunderbird-portable-message-v1");
        digest.WriteString(NormalizeHeader(envelope.Subject));
        digest.WriteString(NormalizeHeader(envelope.MessageId).Trim('<', '>'));
        digest.WriteInt64(envelope.Date?.UtcDateTime.Ticks / TimeSpan.TicksPerSecond ?? -1);
        digest.WriteInt32(payloads.Count);
        foreach (string payload in payloads) digest.WriteString(payload);
        // Legacy item rows had no envelope or body evidence. Completed and interrupted bundles remain readable.
        if (bodyFields is int fields) {
            WriteEnvelope(digest, envelope, source);
            digest.WriteInt32(fields);
            // The writer declares charset=utf-8 for text/plain. A calendar description or vCard note has no charset.
            if ((fields & TextBody) != 0)
                digest.WriteString(source || document.Body.TextCharset != null ? document.Body.Text : null);
            if ((fields & HtmlBody) != 0) digest.WriteString(document.Body.Html);
            // A PST delivery time is source metadata, not necessarily a transport trace in the message.
            if (sourceReceivedDate.HasValue) digest.WriteInt64(sourceReceivedDate.Value.UtcDateTime.Ticks);
        }
        return new ThunderbirdMigrationContentEvidence(payloads.Count, EmailHashing.ToHexLower(digest.Complete()), bodyFields);
    }

    private static void WriteEnvelope(EmailSemanticHashWriter digest, EmailDocument document, bool source) {
        if (source) {
            foreach ((string name, IReadOnlyList<EmailAddress> addresses) in MimeWriter.SelectPortableEnvelope(document,
                includeBccHeader: true)) WriteAddresses(digest, name, addresses);
            return;
        }

        WriteAddresses(digest, "From", document.From == null ? Array.Empty<EmailAddress>() : new[] { document.From });
        WriteAddresses(digest, "Sender", document.Sender == null ? Array.Empty<EmailAddress>() : new[] { document.Sender });
        WriteRecipients("To", EmailRecipientKind.To);
        WriteRecipients("Cc", EmailRecipientKind.Cc);
        WriteRecipients("Bcc", EmailRecipientKind.Bcc);
        WriteRecipients("Reply-To", EmailRecipientKind.ReplyTo);

        void WriteRecipients(string name, EmailRecipientKind kind) => WriteAddresses(digest, name, document.Recipients
            .Where(recipient => recipient.Kind == kind).Select(recipient => recipient.Address).ToArray());
    }

    private static void WriteAddresses(EmailSemanticHashWriter digest, string role, IReadOnlyList<EmailAddress> addresses) {
        digest.WriteString(role);
        digest.WriteInt32(addresses.Count);
        foreach (EmailAddress address in addresses) digest.WriteString(address.Address?.Trim());
    }

    private static string NormalizeHeader(string? value) =>
        string.Join(" ", (value ?? string.Empty).Split(new[] { ' ', '\t', '\r', '\n' },
            StringSplitOptions.RemoveEmptyEntries));
}
