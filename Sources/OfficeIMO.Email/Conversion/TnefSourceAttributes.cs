namespace OfficeIMO.Email;

/// <summary>
/// Finds the raw TNEF attributes that only a TNEF file can hold. The MS-OXTNEF attributes are an older spelling of message
/// fields and MAPI properties, so they are carried by the message model and count as lost only when it has no such value.
/// </summary>
internal static class TnefSourceAttributes {
    // Message status, parent and conversation identifiers, and the modification date describe the stored copy.
    private static readonly HashSet<uint> StoredCopy = new HashSet<uint> { 0x00068007, 0x0001800A, 0x0001800B, 0x00038020 };

    // Owner, sent for, delegate, start, end, owner appointment ID, response requested, priority and original class.
    private static readonly Dictionary<uint, ushort[]> MapiEquivalents = new Dictionary<uint, ushort[]> {
        [0x00060000] = new ushort[] { 0x0042, 0x0044 },
        [0x00060001] = new ushort[] { 0x0042 },
        [0x00060002] = new ushort[] { 0x0044 },
        [0x00030006] = new ushort[] { 0x0060 },
        [0x00030007] = new ushort[] { 0x0061 },
        [0x00050008] = new ushort[] { 0x0062 },
        [0x00040009] = new ushort[] { 0x0063 },
        [0x0004800D] = new ushort[] { 0x0017 },
        [0x00070006] = new ushort[] { 0x004B }
    };
    private const uint From = 0x00008000;

    // Creation and modification dates of the source file, and the icon that Outlook draws for an attachment.
    private static readonly HashSet<uint> AttachmentStoredCopy = new HashSet<uint> { 0x00038012, 0x00038013, 0x00068011 };

    internal static IEnumerable<string> FindUnrepresented(EmailDocument document) => document.TnefAttributes
        .Where(attribute => !IsRepresented(document, attribute.Tag))
        .Concat(document.Attachments.SelectMany(attachment => attachment.TnefAttributes)
            .Where(attribute => !TnefWriter.IsManagedAttachmentAttribute(attribute.Tag) && !AttachmentStoredCopy.Contains(attribute.Tag)))
        .Select(attribute => "TNEF attribute 0x" + attribute.Tag.ToString("X8", CultureInfo.InvariantCulture));

    private static bool IsRepresented(EmailDocument document, uint tag) {
        if (TnefWriter.IsManagedMessageAttribute(tag) || StoredCopy.Contains(tag)) return true;
        if (tag == From) return document.From != null || document.Sender != null;
        return MapiEquivalents.TryGetValue(tag, out ushort[]? ids) &&
            document.MapiProperties.Any(property => property.Name == null && ids.Contains(property.PropertyId));
    }
}
