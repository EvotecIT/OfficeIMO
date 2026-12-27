namespace OfficeIMO.Email.Store;

public sealed partial class EmailStore {
    private static readonly string[] MailboxHeaders = { MboxStatusFlags.HeaderName, MboxReceivedTime.HeaderName };

    /// <summary>
    /// Makes the writer use the stored bytes of a message. They are the most faithful copy, and the only one whose signatures
    /// stay valid. Call it right before the item just read from this store is written.
    /// </summary>
    /// <remarks>
    /// The header says what the rebuilt message would have said: without the Bcc recipients unless they were asked for, and
    /// with the read state, draft state and categories the store holds. A PGP or S/MIME signature does not cover these fields.
    /// A DKIM or ARC signature can, and one that no longer matches follows the signature policy. When that is not possible the
    /// message is rebuilt and the report has the loss. The headers in <paramref name="heldByTarget"/> stay as they are,
    /// because the target keeps that state outside the message and reads it from there.
    /// </remarks>
    private void KeepOriginal(EmailStoreItemReference reference, EmailStoreItem item, EmailSaveOptions options,
        CancellationToken cancellationToken, params string[] heldByTarget) {
        EmailDocument document = item.Document;
        if (!options.IncludeBccHeader && MimeSubjectEditSource.EmbeddedMessagesMayHoldBcc(document, options.MaxNestedMessageDepth)) return;
        byte[]? original = item.OriginalMessage;
        if (original == null && !TryReadOriginalMessage(reference, out original, cancellationToken)) return;

        List<EmailHeader> stored = MimeHeaderEdit.Read(original);
        var names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var added = new List<EmailHeader>();
        if (!options.IncludeBccHeader && stored.Any(static field => IsNamed(field, "Bcc"))) names.Add("Bcc");

        var unchanged = new EmailDocument();
        MimeMessageMetadataProjection.Apply(unchanged, stored);
        Replace(StateHeaders(unchanged), StateHeaders(document));
        Replace(stored.Where(IsMailboxHeader).ToArray(), document.Headers.Where(IsMailboxHeader).ToArray());
        if (names.Count == 0) {
            document.StoredSource = original;
            return;
        }
        var removed = new HashSet<EmailHeader>(stored.Where(field => names.Contains(field.Name.Trim())));
        OfficeSignatureMutationPolicy policy = options.GetSignaturePolicy(writesMime: true);
        List<EmailHeader> invalidated = EmailTransportIntegrity.FindInvalidated(stored, names, policy);
        if (policy == OfficeSignatureMutationPolicy.RemoveInvalidatedSignatures) removed.UnionWith(invalidated);
        document.StoredSource = MimeHeaderEdit.Apply(original, stored, removed, added);
        document.StoredSourceBreaksTransportSignatures = invalidated.Any(static field => EmailTransportIntegrity.IsBodySignature(field.Name.Trim()));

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
        EmailHeader[] StateHeaders(EmailDocument message) => MimeMessageMetadataProjection.CreateHeaders(message)
            .Where(field => !MimeMessageMetadataProjection.IsReceiptHeader(field.Name) && !heldByTarget.Contains(field.Name, StringComparer.OrdinalIgnoreCase)).ToArray();
    }
}
