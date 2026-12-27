namespace OfficeIMO.Email;

/// <summary>
/// Finds the raw TNEF attributes that only a TNEF file can hold. The MS-OXTNEF attributes are an older spelling of message
/// fields and MAPI properties, so an attribute is carried by the message model when the model has the same value.
/// </summary>
internal static class TnefSourceAttributes {
    // Message status, parent and conversation identifiers, and the modification date describe the stored copy.
    private static readonly HashSet<uint> StoredCopy = new HashSet<uint> { 0x00068007, 0x0001800A, 0x0001800B, 0x00038020 };

    // Creation and modification dates of the source file, and the icon that Outlook draws for an attachment.
    private static readonly HashSet<uint> AttachmentStoredCopy = new HashSet<uint> { 0x00038012, 0x00038013, 0x00068011 };

    internal static IEnumerable<string> FindUnrepresented(EmailDocument document) => document.TnefAttributes
        .Where(attribute => !IsRepresented(document, attribute.Tag, attribute.Data))
        .Concat(document.Attachments.SelectMany(attachment => attachment.TnefAttributes)
            .Where(attribute => !TnefWriter.IsManagedAttachmentAttribute(attribute.Tag) && !AttachmentStoredCopy.Contains(attribute.Tag)))
        .Select(attribute => "TNEF attribute 0x" + attribute.Tag.ToString("X8", CultureInfo.InvariantCulture));

    private static bool IsRepresented(EmailDocument document, uint tag, byte[] data) {
        if (TnefWriter.IsManagedMessageAttribute(tag) || StoredCopy.Contains(tag)) return true;
        switch (tag) {
            case 0x00008000: // attFrom
                return TryReadSender(document, data, out string senderName, out string sender) &&
                    (HasIdentity(document, senderName, sender, 0x0C1A, 0x0C1E, 0x0C1F) || HasAuthor(document, senderName, sender));
            case 0x00060000: // attOwner, the organizer of a request and the attendee of a response
                return TryReadOwner(document, data, out string ownerName, out string owner) &&
                    (HasAuthor(document, ownerName, owner) || HasIdentity(document, ownerName, owner, 0x0044, 0x0077, 0x0078));
            case 0x00060001: // attSentFor
                return TryReadOwner(document, data, out string name, out string address) && HasAuthor(document, name, address);
            case 0x00060002: // attDelegate
                return Values(document, 0x0043).OfType<byte[]>().Any(value => value.SequenceEqual(data));
            case 0x00030006: // attDateStart
                return HasDate(data, Values(document, 0x0060), document.Appointment?.Start);
            case 0x00030007: // attDateEnd
                return HasDate(data, Values(document, 0x0061), document.Appointment?.End);
            case 0x00050008: // attAidOwner
                return data.Length >= 4 && Values(document, 0x0062).Any(value => value is int id && id == EmailBinary.ReadInt32(data, 0));
            case 0x00040009: // attRequestRes
                return data.Length >= 2 && Values(document, 0x0063).Any(value => value is bool requested && requested == (EmailBinary.ReadUInt16(data, 0) != 0));
            case 0x0004800D: // attPriority: 1 high, 2 normal, 3 low. Importance counts from 0 for low and priority from -1.
                if (data.Length < 2) return false;
                int priority = EmailBinary.ReadUInt16(data, 0);
                object?[] ranks = Values(document, 0x0017).Select(value => value is int importance ? importance - 1 : value)
                    .Concat(Values(document, 0x0026)).ToArray();
                return ranks.Length == 0 ? priority == 2 : ranks.Any(value => value is int rank && rank == 2 - priority);
            case 0x00070006: // attOriginalMessageClass
                return Values(document, 0x004B).Any(value => string.Equals(value as string, Decode(document, data, 0, data.Length), StringComparison.OrdinalIgnoreCase));
            default:
                return false;
        }
    }

    private static IEnumerable<object?> Values(EmailDocument document, ushort id) =>
        document.MapiProperties.Where(property => property.Name == null && property.PropertyId == id).Select(property => property.Value);

    // The date record counts whole seconds.
    private static bool HasDate(byte[] data, IEnumerable<object?> values, DateTimeOffset? typed) =>
        TnefReader.TryReadDate(data, out DateTimeOffset date) && values.Concat(new object?[] { typed }).Any(value =>
            value is DateTimeOffset time && time.UtcTicks / TimeSpan.TicksPerSecond == date.UtcTicks / TimeSpan.TicksPerSecond);

    /// <summary>Reads the one-off TRP structure of attFrom: type, size, name length and address length, then both texts.</summary>
    private static bool TryReadSender(EmailDocument document, byte[] data, out string name, out string address) {
        name = address = string.Empty;
        if (data.Length < 8 || EmailBinary.ReadUInt16(data, 0) != 4) return false;
        int nameLength = EmailBinary.ReadUInt16(data, 4), addressLength = EmailBinary.ReadUInt16(data, 6);
        if (8 + nameLength + addressLength > data.Length) return false;
        name = Decode(document, data, 8, nameLength);
        address = Decode(document, data, 8 + nameLength, addressLength);
        return true;
    }

    /// <summary>Reads the counted name and the counted address of attOwner and attSentFor.</summary>
    private static bool TryReadOwner(EmailDocument document, byte[] data, out string name, out string address) {
        name = address = string.Empty;
        if (data.Length < 4) return false;
        int nameLength = EmailBinary.ReadUInt16(data, 0);
        if (4 + nameLength > data.Length) return false;
        int addressLength = EmailBinary.ReadUInt16(data, 2 + nameLength);
        if (4 + nameLength + addressLength > data.Length) return false;
        name = Decode(document, data, 2, nameLength);
        address = Decode(document, data, 4 + nameLength, addressLength);
        return true;
    }

    private static string Decode(EmailDocument document, byte[] data, int offset, int length) {
        int end = Array.IndexOf(data, (byte)0, offset, length);
        return MimeTextCodec.DecodeText(data.Skip(offset).Take((end < 0 ? offset + length : end) - offset).ToArray(),
            document.OutlookCodePage ?? 1252, new List<EmailDiagnostic>(), "tnef");
    }

    private static bool HasAuthor(EmailDocument document, string name, string address) =>
        HasIdentity(document, name, address, 0x0042, 0x0064, 0x0065) ||
        new[] { document.From, document.Sender }.Any(author => author != null && IsSameIdentity(name, address, author.DisplayName, author.AddressType, author.Address));

    private static bool HasIdentity(EmailDocument document, string name, string address, ushort nameId, ushort typeId, ushort addressId) =>
        IsSameIdentity(name, address, Values(document, nameId).FirstOrDefault() as string, Values(document, typeId).FirstOrDefault() as string,
            Values(document, addressId).FirstOrDefault() as string);

    private static bool IsSameIdentity(string name, string address, string? otherName, string? otherType, string? otherAddress) {
        int colon = address.IndexOf(':');
        string mailbox = address.Substring(colon + 1);
        bool sameName = IsSameText(name, otherName);
        // Without an address the name is all there is. A directory path of one Exchange organization can be resolved to an SMTP address.
        if (mailbox.Length == 0 || address.StartsWith("EX:", StringComparison.OrdinalIgnoreCase) &&
            !string.Equals(otherType, "EX", StringComparison.OrdinalIgnoreCase)) return name.Length > 0 && sameName;
        return string.Equals(mailbox, otherAddress, StringComparison.OrdinalIgnoreCase) &&
            (sameName || name.Length == 0 || name.Equals(mailbox, StringComparison.OrdinalIgnoreCase));
    }

    // The attribute is limited to one code page, so other letters are replaced in it.
    private static bool IsSameText(string attribute, string? value) => value != null && attribute.Length == value.Length &&
        attribute.Zip(value, static (left, right) => left == right || right > '\u007F').All(static same => same);
}
