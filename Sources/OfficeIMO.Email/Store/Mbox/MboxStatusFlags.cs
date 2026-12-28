using OfficeIMO.Email;

namespace OfficeIMO.Email.Store;

/// <summary>
/// Maps the mbox <c>X-Status</c> convention (A answered, F flagged, D deleted) to the store's shared
/// message-flag properties, so flags survive conversion between mbox, EML, Maildir and EMLX.
/// The read state travels separately through the <c>Status</c> header.
/// </summary>
internal static class MboxStatusFlags {
    internal const string HeaderName = "X-Status";
    internal const string AnsweredProperty = "Emlx:Flag:Answered";
    internal const string FlaggedProperty = "Emlx:Flag:Flagged";
    internal const string DeletedProperty = "Emlx:Flag:Deleted";
    internal const string ForwardedProperty = "Emlx:Flag:Forwarded";

    /// <summary>The state the header has a letter for.</summary>
    internal static readonly string[] HeaderState = { "Answered", "Flagged", "Deleted" };

    // MS-OXOMSG 2.2.1.14 defines Outlook's reply and forward history values.
    internal static readonly MapiPropertyKey<int> LastVerbExecuted =
        new MapiPropertyKey<int>("PidTagLastVerbExecuted", 0x1081, MapiPropertyType.Integer32);
    internal const int RepliedVerb = 102;
    internal const int RepliedToAllVerb = 103;
    internal const int ForwardedVerb = 104;

    /// <summary>True for a message marked answered by its mailbox or by Outlook's reply history.</summary>
    internal static bool IsAnswered(EmailDocument document) => IsSet(document, AnsweredProperty) ||
        document.Mapi.GetNullableValue(LastVerbExecuted) is RepliedVerb or RepliedToAllVerb;

    /// <summary>True for a message marked forwarded by its mailbox or by Outlook's forward history.</summary>
    internal static bool IsForwarded(EmailDocument document) => IsSet(document, ForwardedProperty) ||
        document.Mapi.GetNullableValue(LastVerbExecuted) == ForwardedVerb;

    /// <summary>True for a message flagged by its mailbox or by an Outlook follow-up flag.</summary>
    internal static bool IsFlagged(EmailDocument document) => IsSet(document, FlaggedProperty) ||
        document.MessageMetadata.FollowUp.Status == OutlookFollowUpStatus.Flagged;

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
        bool answered = IsAnswered(document);
        bool flagged = IsFlagged(document);
        bool deleted = IsSet(document, DeletedProperty);
        bool known = answered || flagged || deleted ||
            document.Properties.ContainsKey(AnsweredProperty) ||
            document.Properties.ContainsKey(FlaggedProperty) ||
            document.Properties.ContainsKey(DeletedProperty);
        if (!known) return;
        // A header that already says this stays as it is, also when it is empty or has its letters in another order.
        EmailHeader[] stored = document.Headers.Where(header =>
            string.Equals(header.Name, HeaderName, StringComparison.OrdinalIgnoreCase)).ToArray();
        if (stored.Length == 1 && stored[0].Value is string current && current.IndexOf('A') >= 0 == answered &&
            current.IndexOf('F') >= 0 == flagged && current.IndexOf('D') >= 0 == deleted) return;
        // Flags other than A, F and D (such as T for a draft) have no shared property; keep them as they were.
        var other = new StringBuilder();
        for (int index = document.Headers.Count - 1; index >= 0; index--) {
            if (string.Equals(document.Headers[index].Name, HeaderName, StringComparison.OrdinalIgnoreCase)) {
                foreach (char flag in document.Headers[index].Value ?? string.Empty) {
                    if (flag != 'A' && flag != 'F' && flag != 'D' && !char.IsWhiteSpace(flag) &&
                        other.ToString().IndexOf(flag) < 0) {
                        other.Insert(0, flag);
                    }
                }
                document.HeaderList.RemoveAt(index);
            }
        }
        var value = new StringBuilder(3 + other.Length);
        if (answered) value.Append('A');
        if (flagged) value.Append('F');
        if (deleted) value.Append('D');
        value.Append(other);
        if (value.Length > 0) document.HeaderList.Add(new EmailHeader(HeaderName, value.ToString()));
    }

    internal static bool IsSet(EmailDocument document, string name) =>
        document.Properties.TryGetValue(name, out object? value) && value is bool enabled && enabled;
}
