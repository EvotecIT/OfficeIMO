using OfficeIMO.Email;

namespace OfficeIMO.Email.Store;

/// <summary>
/// Values the PST writer creates for an item that has none of its own, and the comparison that recognises them when a
/// written item is verified. The writer and the comparison share these definitions, so they cannot drift apart.
/// </summary>
internal static class PstWriterProjection {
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
            AcceptDocument(accepted, source, destination, "document");
            return accepted;
        }, cancellationToken);

    private static void AcceptDocument(HashSet<string> accepted, EmailDocument source, EmailDocument destination,
        string prefix) {
        if (source.MessageClass == null && destination.MessageClass == MsgWriter.ResolveMessageClass(source)) {
            accepted.Add(prefix + "/message-class");
        }
        // The charset names the encoding of the source bytes. A PST stores the decoded body, which is compared itself.
        if (destination.Body.TextCharset == null && source.Body.Text != null &&
            source.Body.Text == destination.Body.Text) accepted.Add(prefix + "/body/text-charset");
        if (destination.Body.HtmlCharset == null && source.Body.Html != null &&
            source.Body.Html == destination.Body.Html) accepted.Add(prefix + "/body/html-charset");

        string properties = prefix + "/mapi";
        AcceptStored(accepted, properties, MsgWriter.CreateMessageProperties(source, new List<EmailDiagnostic>(),
            prefix, new EmailWriterOptions(), source.Format == EmailFileFormat.OutlookTemplate).Properties,
            destination.MapiProperties);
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
                AcceptDocument(accepted, embedded, writtenEmbedded, path + "/embedded");
            }
        }

        void AcceptDisplayList(MapiPropertyKey<string> key, EmailRecipientKind kind) {
            if (Has(source.MapiProperties, key)) return;
            AcceptStored(accepted, properties, new[] {
                new MapiProperty(key.GetStandardPropertyId(), key.PreferredType, JoinDisplayRecipients(source, kind))
            }, destination.MapiProperties);
        }
    }

    private static void AcceptStored(HashSet<string> accepted, string prefix, IEnumerable<MapiProperty> expected,
        IEnumerable<MapiProperty> stored) {
        ILookup<uint, MapiProperty> storedByTag = stored.Where(property => property.Name == null)
            .ToLookup(property => property.PropertyTag);
        foreach (IGrouping<uint, MapiProperty> group in expected.Where(property => property.Name == null)
                     .GroupBy(property => property.PropertyTag)) {
            MapiProperty[] matches = storedByTag[group.Key].ToArray();
            if (matches.Length != 1 || group.Count() != 1 || !IsSameValue(group.First().Value, matches[0].Value)) continue;
            accepted.Add(string.Concat(prefix, "/", EmailSemanticSnapshotBuilder.DescribeStandard(matches[0]), "/0000/value"));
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
