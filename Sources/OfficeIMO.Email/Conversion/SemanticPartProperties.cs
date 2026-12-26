namespace OfficeIMO.Email;

/// <summary>
/// The MAPI properties that can be read back from the calendar or vCard part an EML file gets for an appointment, task or
/// contact. A source property with the same value is carried by that part, so converting the message does not lose it.
/// </summary>
internal sealed class SemanticPartProperties {
    private static readonly SemanticPartProperties Empty = new SemanticPartProperties(Array.Empty<MapiProperty>());
    private readonly IReadOnlyList<MapiProperty> _properties;

    private SemanticPartProperties(IReadOnlyList<MapiProperty> properties) => _properties = properties;

    internal static SemanticPartProperties Create(EmailDocument document, long maxOutputBytes) {
        // Reading the part back changes the addresses and recipients, so the copy has its own.
        var copy = new EmailDocument { Subject = document.Subject, From = document.From?.Clone(), Sender = document.Sender?.Clone() };
        foreach (EmailRecipient recipient in document.Recipients) copy.AddRecipient(recipient.Clone());
        var diagnostics = new List<EmailDiagnostic>();
        bool projected;
        try {
            projected = document.OutlookItemKind switch {
                OutlookItemKind.Appointment or OutlookItemKind.Task => ReadCalendar(IcsCalendarCodec.Create(document, maxOutputBytes)),
                OutlookItemKind.Contact when document.Contact != null => ReadCard(VCardCodec.CreateWithoutPhoto(document, maxOutputBytes)),
                _ => false
            };
        } catch (Exception exception) when (exception is InvalidOperationException or InvalidDataException or NotSupportedException) {
            // An item without the fields its part requires is reported by the portable content analysis.
            return Empty;
        }
        return projected
            ? new SemanticPartProperties(MsgWriter.CreateMessageProperties(copy, diagnostics, "semantic-content").Properties)
            : Empty;

        bool ReadCalendar(byte[] calendar) => IcsCalendarCodec.TryProject(Encoding.UTF8.GetString(calendar), copy, diagnostics, "calendar",
            limits: ContentLineLoadOptions.ForOwnOutput(calendar));

        bool ReadCard(byte[] card) => VCardCodec.TryProject(Encoding.UTF8.GetString(card), copy, diagnostics, "contact",
            ContentLineLoadOptions.ForOwnOutput(card));
    }

    internal bool Holds(MapiProperty source) => _properties.Any(property =>
        (source.Name == null ? property.Name == null && property.PropertyId == source.PropertyId : source.Name.Equals(property.Name)) &&
        HasSameValue(source.Value, property.Value));

    private static bool HasSameValue(object? source, object? carried) => source is Array left && carried is Array right
        ? left.Cast<object?>().SequenceEqual(right.Cast<object?>())
        : source is DateTimeOffset sourceTime && carried is DateTimeOffset carriedTime
            ? sourceTime.UtcDateTime == carriedTime.UtcDateTime
            : Equals(source, carried);
}
