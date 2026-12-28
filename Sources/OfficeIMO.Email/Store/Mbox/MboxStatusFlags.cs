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
        document.HasFlagsFromHeader = true;
        document.Properties[AnsweredProperty] = value.IndexOf('A') >= 0;
        document.Properties[FlaggedProperty] = value.IndexOf('F') >= 0;
        document.Properties[DeletedProperty] = value.IndexOf('D') >= 0;
    }

    /// <summary>Puts the state of the message in its headers.</summary>
    internal static void WriteToHeaders(EmailDocument document) {
        IReadOnlyList<EmailHeader> headers = GetHeadersWithState(document);
        if (ReferenceEquals(headers, document.Headers)) return;
        document.HeaderList.Clear();
        document.HeaderList.AddRange(headers);
    }

    /// <summary>The headers of the message with its state in <c>X-Status</c>, or its own list when that already says the same.</summary>
    internal static IReadOnlyList<EmailHeader> GetHeadersWithState(EmailDocument document) {
        bool answered = IsAnswered(document);
        bool flagged = IsFlagged(document);
        bool deleted = IsSet(document, DeletedProperty);
        if (!IsStateKnown(document)) return document.Headers;
        // A header that already says this stays as it is, also when it is empty or has its letters in another order.
        EmailHeader[] stored = document.Headers.Where(IsStatusHeader).ToArray();
        if (stored.Length == 1 && stored[0].Value is string current && current.IndexOf('A') >= 0 == answered &&
            current.IndexOf('F') >= 0 == flagged && current.IndexOf('D') >= 0 == deleted) return document.Headers;
        // Flags other than A, F and D (such as T for a draft) have no shared property; keep them as they were.
        string other = string.Concat(stored.SelectMany(static header => header.Value ?? string.Empty)
            .Where(static flag => flag is not ('A' or 'F' or 'D') && !char.IsWhiteSpace(flag)).Distinct());
        string value = string.Concat(answered ? "A" : null, flagged ? "F" : null, deleted ? "D" : null, other);
        if (value.Length == 0 && stored.Length == 0) return document.Headers;
        List<EmailHeader> headers = document.Headers.Where(static header => !IsStatusHeader(header)).ToList();
        if (value.Length > 0) headers.Add(new EmailHeader(HeaderName, value));
        return headers;
    }

    /// <summary>Names the flags in the header of a message that is no longer marked so.</summary>
    internal static IEnumerable<string> FindClearedInHeader(EmailDocument document) => !IsStateKnown(document) ? Array.Empty<string>()
        : HeaderState.Where(flag => IsInHeader(document, flag) && !(flag switch {
            "Answered" => IsAnswered(document),
            "Flagged" => IsFlagged(document),
            _ => IsSet(document, DeletedProperty)
        }));

    // A header that nobody read, such as one the caller added, stays as it is.
    private static bool IsStateKnown(EmailDocument document) => document.HasFlagsFromHeader || IsAnswered(document) || IsFlagged(document) ||
        document.Properties.ContainsKey(AnsweredProperty) || document.Properties.ContainsKey(FlaggedProperty) ||
        document.Properties.ContainsKey(DeletedProperty);

    /// <summary>True when an <c>X-Status</c> header of the message has the letter of a flag, which is its first one.</summary>
    internal static bool IsInHeader(EmailDocument document, string flag) =>
        document.Headers.Any(header => IsStatusHeader(header) && header.Value?.IndexOf(flag[0]) >= 0);

    private static bool IsStatusHeader(EmailHeader header) => string.Equals(header.Name, HeaderName, StringComparison.OrdinalIgnoreCase);

    internal static bool IsFlagProperty(string name) => name is AnsweredProperty or FlaggedProperty or DeletedProperty or ForwardedProperty;

    internal static bool IsSet(EmailDocument document, string name) =>
        document.Properties.TryGetValue(name, out object? value) && value is bool enabled && enabled;
}
