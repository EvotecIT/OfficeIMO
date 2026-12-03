using OfficeIMO.Email;

namespace OfficeIMO.Email.Store;

/// <summary>Projects the mailbox flags Thunderbird can restore from its native mbox headers.</summary>
internal static class ThunderbirdMboxStatus {
    private const string Status = "X-Mozilla-Status";
    private const string Status2 = "X-Mozilla-Status2";
    private const int Read = 0x0001;
    private const int Replied = 0x0002;
    private const int Marked = 0x0004;
    private const int Forwarded = 0x1000;

    // MS-OXOMSG 2.2.1.14 defines Outlook's reply and forward history values.
    private static readonly MapiPropertyKey<int> LastVerbExecuted =
        new MapiPropertyKey<int>("PidTagLastVerbExecuted", 0x1081, MapiPropertyType.Integer32);

    /// <summary>Derives native flags and separately reports deletion intent for the migration report.</summary>
    internal static int GetFlags(EmailDocument document, out bool deleted) {
        int flags = document.MessageMetadata.IsRead == true ? Read : 0;
        int? lastVerb = document.Mapi.GetNullableValue(LastVerbExecuted);
        if (lastVerb is 102 or 103 || IsSet(document, MboxStatusFlags.AnsweredProperty)) flags |= Replied;
        if (document.MessageMetadata.FollowUp.Status == OutlookFollowUpStatus.Flagged ||
            IsSet(document, MboxStatusFlags.FlaggedProperty)) flags |= Marked;
        if (lastVerb == 104 || IsSet(document, "Emlx:Flag:Forwarded")) flags |= Forwarded;
        // Thunderbird's Expunged flag hides a message and makes its content eligible for compaction.
        deleted = IsSet(document, MboxStatusFlags.DeletedProperty);
        return flags;
    }

    /// <summary>Removes stale native status headers before the mailbox writer emits the leading pair.</summary>
    internal static void RemoveHeaders(EmailDocument document) {
        for (int index = document.Headers.Count - 1; index >= 0; index--) {
            string name = document.Headers[index].Name;
            if (IsHeader(name, Status) || IsHeader(name, Status2)) document.Headers.RemoveAt(index);
        }
    }

    /// <summary>Verifies that there is exactly one well-formed native header pair and reads the complete flag word.</summary>
    internal static bool TryReadFromHeaders(EmailDocument document, out int flags) {
        flags = 0;
        uint? low = null;
        uint? high = null;
        foreach (EmailHeader header in document.Headers) {
            if (IsHeader(header.Name, Status)) {
                if (low.HasValue || !TryReadHexWord(header, 4, out uint word)) return false;
                low = word;
            } else if (IsHeader(header.Name, Status2)) {
                if (high.HasValue || !TryReadHexWord(header, 8, out uint word) || (word & 0xFFFF) != 0) return false;
                high = word;
            }
        }
        if (!low.HasValue || !high.HasValue) return false;
        flags = unchecked((int)(low.Value | high.Value));
        return true;
    }

    private static bool TryReadHexWord(EmailHeader header, int digits, out uint value) =>
        uint.TryParse(header.Value, NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture, out value) &&
        header.Value.Length == digits;

    private static bool IsHeader(string name, string expected) => string.Equals(name, expected, StringComparison.OrdinalIgnoreCase);

    private static bool IsSet(EmailDocument document, string name) =>
        document.Properties.TryGetValue(name, out object? value) && value is true;
}
