using OfficeIMO.Email;

namespace OfficeIMO.Email.Store;

internal sealed class ThunderbirdMigrationContentEvidence {
    private ThunderbirdMigrationContentEvidence(int attachmentCount, string digest) {
        AttachmentCount = attachmentCount;
        Digest = digest;
    }

    internal int AttachmentCount { get; }
    internal string Digest { get; }

    internal static ThunderbirdMigrationContentEvidence Read(EmailDocument document,
        CancellationToken cancellationToken) {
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
        using var digest = new EmailSemanticHashWriter(key: null);
        digest.WriteString("thunderbird-portable-message-v1");
        digest.WriteString(NormalizeHeader(document.Subject));
        digest.WriteString(NormalizeHeader(document.MessageId).Trim('<', '>'));
        digest.WriteInt64(document.Date?.UtcDateTime.Ticks / TimeSpan.TicksPerSecond ?? -1);
        digest.WriteInt32(payloads.Count);
        foreach (string payload in payloads) digest.WriteString(payload);
        return new ThunderbirdMigrationContentEvidence(payloads.Count, EmailHashing.ToHexLower(digest.Complete()));
    }

    private static string NormalizeHeader(string? value) =>
        string.Join(" ", (value ?? string.Empty).Split(new[] { ' ', '\t', '\r', '\n' },
            StringSplitOptions.RemoveEmptyEntries));
}
