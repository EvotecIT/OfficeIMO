using OfficeIMO.Email;

namespace OfficeIMO.Email.Store;

/// <summary>
/// Values the PST writer creates for an item that has none of its own, and the comparison that recognises them when a
/// written item is verified. The writer and the comparison share these definitions, so they cannot drift apart.
/// </summary>
internal static class PstWriterProjection {
    private const string Root = "document";

    /// <summary>Adds the recipient-table properties a newly composed recipient needs and its source does not have.</summary>
    internal static void AddRecipientDefaults(MsgPropertyBuilder properties, EmailRecipient recipient) {
        // Existing Table Context rows are sparse. Supply defaults only for newly composed recipients.
        if (Has(recipient.MapiProperties, MapiKnownProperties.PidTag.LtpRowId)) return;
        if (!Has(recipient.MapiProperties, MapiKnownProperties.PidTag.Responsibility)) {
            properties.Set(MapiKnownProperties.PidTag.Responsibility, false);
        }
        if (!Has(recipient.MapiProperties, MapiKnownProperties.PidTag.DisplayNamePrintable)) {
            properties.Set(MapiKnownProperties.PidTag.DisplayNamePrintable, MapiPropertyType.String8,
                recipient.Address.DisplayName ?? recipient.Address.Address);
        }
        if (!Has(recipient.MapiProperties, MapiKnownProperties.PidTag.SendRichInfo)) {
            properties.Set(MapiKnownProperties.PidTag.SendRichInfo, false);
        }
    }

    /// <summary>The display list a PST item keeps for one recipient kind.</summary>
    internal static string? JoinDisplayRecipients(EmailDocument document, EmailRecipientKind kind) {
        string[] values = document.Recipients.Where(recipient => recipient.Kind == kind)
            .Select(recipient => string.IsNullOrWhiteSpace(recipient.Address.DisplayName)
                ? recipient.Address.Address
                : recipient.Address.DisplayName!)
            .Where(value => !string.IsNullOrWhiteSpace(value)).Select(value => value!).ToArray();
        return values.Length == 0 ? null : string.Join("; ", values);
    }

    /// <summary>
    /// Compares a source message with the PST item written from it. A difference is accepted only when the PST stores
    /// the exact source value, or when the source has no such value and the PST holds the one the writer creates.
    /// </summary>
    internal static EmailSemanticComparisonReport Compare(EmailDocument source, EmailDocument destination,
        EmailSemanticComparisonOptions options, CancellationToken cancellationToken) =>
        EmailSemanticComparer.Compare(source, destination, options, () => {
            var accepted = new HashSet<string>(StringComparer.Ordinal);
            AcceptDocument(accepted, source, destination, Root, options, cancellationToken);
            return accepted;
        }, cancellationToken);

    private static void AcceptDocument(HashSet<string> accepted, EmailDocument source, EmailDocument destination,
        string prefix, EmailSemanticComparisonOptions options, CancellationToken cancellationToken) {
        if (source.MessageClass == null && destination.MessageClass == MsgWriter.ResolveMessageClass(source)) {
            accepted.Add(prefix + "/message-class");
        }
        // The charset names the encoding of the source bytes. A PST stores the decoded body, which is compared itself.
        if (destination.Body.TextCharset == null && source.Body.Text != null &&
            source.Body.Text == destination.Body.Text) accepted.Add(prefix + "/body/text-charset");
        if (destination.Body.HtmlCharset == null && source.Body.Html != null &&
            source.Body.Html == destination.Body.Html) accepted.Add(prefix + "/body/html-charset");
        // The reader derives the text of an item that has only a rich body, so the same derivation is no difference.
        if (source.Body.Text == null && destination.Body.Text != null && source.Body.Html == destination.Body.Html &&
            source.Body.Rtf == destination.Body.Rtf &&
            destination.Body.Text == PstHtmlBodyText.FromRichBody(source.Body, int.MaxValue, cancellationToken)) {
            accepted.Add(prefix + "/body/text");
            accepted.Add(prefix + "/mapi/p-1000-001F/0000/value");
        }
        // A PST has no multipart containers. The body, content IDs, locations and image bytes are compared themselves.
        if (source.Body.IsHtmlRelatedRoot && source.Body.Html != null &&
            source.Body.Html == destination.Body.Html) accepted.Add(prefix + "/body/html-related-root");

        string properties = prefix + "/mapi";
        MsgPropertyBuilder expected = MsgWriter.CreateMessageProperties(source, new List<EmailDiagnostic>(),
            prefix, new EmailSaveOptions(), source.Format == EmailFileFormat.OutlookTemplate);
        PstMailboxMetadata.AddMessageState(expected, source);
        AcceptStored(accepted, properties, expected.Properties, destination.MapiProperties);
        AcceptDisplayList(MapiKnownProperties.PidTag.DisplayTo, EmailRecipientKind.To);
        AcceptDisplayList(MapiKnownProperties.PidTag.DisplayCc, EmailRecipientKind.Cc);
        AcceptDisplayList(MapiKnownProperties.PidTag.DisplayBcc, EmailRecipientKind.Bcc);

        for (int index = 0; index < Math.Min(source.Recipients.Count, destination.Recipients.Count); index++) {
            EmailRecipient recipient = source.Recipients[index];
            string path = string.Concat(prefix, "/recipients/", index.ToString("D8", CultureInfo.InvariantCulture), "/mapi");
            IList<MapiProperty> stored = destination.Recipients[index].MapiProperties;
            var defaults = new MsgPropertyBuilder(Array.Empty<MapiProperty>());
            AddRecipientDefaults(defaults, recipient);
            AcceptStored(accepted, path, defaults.Properties, stored);
            if (!Has(recipient.MapiProperties, MapiKnownProperties.PidTag.LtpRowVer)) {
                AcceptStored(accepted, path, new[] { PstTableContextWriter.CreateRowVersion() }, stored);
            }
        }

        EmailAttachment[] attachments = OutlookTaskCommunicationAttachmentProjection.GetWritableAttachments(source);
        EmailAttachment[] written = OutlookTaskCommunicationAttachmentProjection.GetWritableAttachments(destination);
        for (int index = 0; index < Math.Min(attachments.Length, written.Length); index++) {
            string path = string.Concat(prefix, "/attachments/", index.ToString("D8", CultureInfo.InvariantCulture));
            AcceptStored(accepted, path + "/mapi",
                EmailSemanticSnapshotBuilder.CreateAttachmentProperties(attachments[index], index, path).Properties,
                written[index].MapiProperties);
            if (attachments[index].EmbeddedDocument is EmailDocument embedded &&
                written[index].EmbeddedDocument is EmailDocument writtenEmbedded) {
                cancellationToken.ThrowIfCancellationRequested();
                // Found once and used for this document and for the attached message on its own. Looking again for
                // the second use would double the work at every nesting level.
                var embeddedAccepted = new HashSet<string>(StringComparer.Ordinal);
                AcceptDocument(embeddedAccepted, embedded, writtenEmbedded, Root, options, cancellationToken);
                foreach (string item in embeddedAccepted) accepted.Add(path + "/embedded" + item.Substring(Root.Length));
                AcceptParsedMessage(attachments[index], embedded, writtenEmbedded, embeddedAccepted, path);
            } else if (attachments[index].StructuredStorageStreams.Count > 0 && !HasOriginalBytes(attachments[index]) &&
                written[index].StructuredStorageStreams.Count > 0) {
                // Every stream is compared itself.
                AcceptCalculatedSize(path);
            }
            if (attachments[index].IsMimeRelated && IsReferencedByBody(written[index])) accepted.Add(path + "/mime-related");
        }

        // A PST stores an attached message as an item, not as its original bytes. A signature covers those bytes, so a
        // protected message is never accepted without them, unless its own source already kept it as an item.
        void AcceptParsedMessage(EmailAttachment attachment, EmailDocument embedded, EmailDocument writtenEmbedded,
            ISet<string> embeddedAccepted, string path) {
            bool isStoredItem = attachment.MapiAttachMethod == 5 && !HasOriginalBytes(attachment);
            if (attachment.MimeDecodingWasAmbiguous || (embedded.Protection.IsProtected && !isStoredItem) ||
                !EmailSemanticComparer.Compare(embedded, writtenEmbedded, options, () => embeddedAccepted, cancellationToken).IsMatch) return;
            accepted.Add(path + "/content");
            AcceptCalculatedSize(path);
        }

        // PidTagAttachSize counts the bytes the attachment object takes up in its own store. The writer calculates it for
        // the PST it creates, and the reader reports it as the length of an object without content bytes.
        void AcceptCalculatedSize(string path) {
            accepted.Add(path + "/content-unavailable");
            accepted.Add(path + "/mapi/p-0E20-0003/0000/value");
        }

        void AcceptDisplayList(MapiPropertyKey<string> key, EmailRecipientKind kind) {
            if (Has(source.MapiProperties, key)) return;
            AcceptStored(accepted, properties, new[] {
                new MapiProperty(key.GetStandardPropertyId(), key.PreferredType, JoinDisplayRecipients(source, kind))
            }, destination.MapiProperties);
        }
    }

    private static bool HasOriginalBytes(EmailAttachment attachment) =>
        attachment.Content != null || attachment.ContentSource != null;

    // PidTagAttachFlags bit 0x4 marks an attachment the HTML body refers to.
    private static bool IsReferencedByBody(EmailAttachment attachment) =>
        (attachment.Mapi.GetNullableValue(MapiKnownProperties.PidTag.AttachFlags) & 0x4) == 0x4;

    private static void AcceptStored(HashSet<string> accepted, string prefix, IEnumerable<MapiProperty> expected,
        IEnumerable<MapiProperty> stored) {
        ILookup<string?, MapiProperty> storedByIdentity = stored.ToLookup(EmailSemanticSnapshotBuilder.DescribeNumeric);
        foreach (IGrouping<string?, MapiProperty> group in expected.GroupBy(EmailSemanticSnapshotBuilder.DescribeNumeric)) {
            if (group.Key == null) continue;
            MapiProperty[] matches = storedByIdentity[group.Key].ToArray();
            if (matches.Length != 1 || group.Count() != 1 || !IsSameValue(group.First().Value, matches[0].Value)) continue;
            accepted.Add(string.Concat(prefix, "/", group.Key, "/0000/value"));
        }
    }

    // A PST stores times in UTC, so the same instant with another offset is the same stored value.
    private static bool IsSameValue(object? expected, object? stored) =>
        expected is DateTimeOffset expectedTime && stored is DateTimeOffset storedTime
            ? expectedTime.UtcTicks == storedTime.UtcTicks
            : EmailSemanticValueDigest.Compute(expected, null).SequenceEqual(EmailSemanticValueDigest.Compute(stored, null));

    private static bool Has(IEnumerable<MapiProperty> properties, MapiPropertyKey key) =>
        properties.Any(property => key.MatchesIdentity(property));
}
