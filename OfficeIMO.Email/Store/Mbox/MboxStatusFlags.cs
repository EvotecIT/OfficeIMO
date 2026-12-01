using OfficeIMO.Email;

namespace OfficeIMO.Email.Store;

/// <summary>
/// Maps the mbox <c>X-Status</c> convention (A answered, F flagged, D deleted) to the store's shared
/// message-flag properties, so flags survive conversion between mbox, Maildir and EMLX.
/// The read state travels separately through the <c>Status</c> header.
/// </summary>
internal static class MboxStatusFlags {
    internal const string HeaderName = "X-Status";
    internal const string AnsweredProperty = "Emlx:Flag:Answered";
    internal const string FlaggedProperty = "Emlx:Flag:Flagged";
    internal const string DeletedProperty = "Emlx:Flag:Deleted";

    internal static void ApplyFromHeaders(EmailDocument document) {
        // Some writers append a second X-Status instead of replacing the first; the flags of every copy apply.
        string? value = null;
        foreach (EmailHeader header in document.Headers) {
            if (string.Equals(header.Name, HeaderName, StringComparison.OrdinalIgnoreCase)) {
                value = string.Concat(value, header.Value);
            }
        }
        if (value == null) return;
        document.Properties[AnsweredProperty] = value.IndexOf('A') >= 0;
        document.Properties[FlaggedProperty] = value.IndexOf('F') >= 0;
        document.Properties[DeletedProperty] = value.IndexOf('D') >= 0;
    }

    internal static void WriteToHeaders(EmailDocument document) {
        bool answered = IsSet(document, AnsweredProperty);
        bool flagged = IsSet(document, FlaggedProperty) ||
            document.MessageMetadata.FollowUp.Status == OutlookFollowUpStatus.Flagged;
        bool deleted = IsSet(document, DeletedProperty);
        bool known = answered || flagged || deleted ||
            document.Properties.ContainsKey(AnsweredProperty) ||
            document.Properties.ContainsKey(FlaggedProperty) ||
            document.Properties.ContainsKey(DeletedProperty);
        if (!known) return;
        for (int index = document.Headers.Count - 1; index >= 0; index--) {
            if (string.Equals(document.Headers[index].Name, HeaderName, StringComparison.OrdinalIgnoreCase)) {
                document.Headers.RemoveAt(index);
            }
        }
        var value = new StringBuilder(3);
        if (answered) value.Append('A');
        if (flagged) value.Append('F');
        if (deleted) value.Append('D');
        if (value.Length > 0) document.Headers.Add(new EmailHeader(HeaderName, value.ToString()));
    }

    private static bool IsSet(EmailDocument document, string name) =>
        document.Properties.TryGetValue(name, out object? value) && value is bool enabled && enabled;
}
