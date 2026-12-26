namespace OfficeIMO.Email.Store;

public sealed partial class EmailStore {
    private static readonly string[] MailboxHeaders = { MboxStatusFlags.HeaderName, MboxReceivedTime.HeaderName };

    /// <summary>
    /// Makes the writer use the stored bytes of a signed or encrypted message, because a rebuilt one fails verification. Call
    /// it right before the item just read from this store is written.
    /// </summary>
    /// <remarks>
    /// The header says what the rebuilt message would have said: without the Bcc recipients unless they were asked for, and
    /// with the read state, draft state and categories the store holds. A signature does not cover these fields. When that is
    /// not possible the message is rebuilt and the report has the loss.
    /// </remarks>
    private void KeepSignedOriginal(EmailStoreItemReference reference, EmailDocument document, EmailSaveOptions options,
        CancellationToken cancellationToken) {
        if (!document.Protection.IsProtected ||
            !options.IncludeBccHeader && MimeSubjectEditSource.EmbeddedMessagesMayHoldBcc(document) ||
            !TryReadOriginalMessage(reference, out byte[]? original, cancellationToken)) return;

        List<EmailHeader> stored = MimeHeaderEdit.Read(original);
        var names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var added = new List<EmailHeader>();
        if (!options.IncludeBccHeader && stored.Any(static field => IsNamed(field, "Bcc"))) names.Add("Bcc");

        var unchanged = new EmailDocument();
        MimeMessageMetadataProjection.Apply(unchanged, stored);
        Replace(StateHeaders(unchanged), StateHeaders(document));
        Replace(stored.Where(IsMailboxHeader).ToArray(), document.Headers.Where(IsMailboxHeader).ToArray());
        document.StoredSource = names.Count == 0 ? original : MimeHeaderEdit.Apply(original, names, added);

        void Replace(IReadOnlyList<EmailHeader> before, IReadOnlyList<EmailHeader> after) {
            foreach (string name in before.Concat(after).Select(static field => field.Name).Distinct(StringComparer.OrdinalIgnoreCase)) {
                EmailHeader[] wanted = after.Where(field => IsNamed(field, name)).ToArray();
                if (before.Where(field => IsNamed(field, name)).Select(static field => field.Value)
                    .SequenceEqual(wanted.Select(static field => field.Value))) continue;
                names.Add(name);
                added.AddRange(wanted);
            }
        }

        static bool IsNamed(EmailHeader field, string name) => string.Equals(field.Name, name, StringComparison.OrdinalIgnoreCase);
        static bool IsMailboxHeader(EmailHeader field) => MailboxHeaders.Contains(field.Name, StringComparer.OrdinalIgnoreCase);
        static EmailHeader[] StateHeaders(EmailDocument message) => MimeMessageMetadataProjection.CreateHeaders(message)
            .Where(static field => !MimeMessageMetadataProjection.IsReceiptHeader(field.Name)).ToArray();
    }
}
