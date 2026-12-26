namespace OfficeIMO.Email;

internal static partial class EmailComposer {
    private const int MaxReferencesCharacters = 64 * 1024;
    // MS-OXOMSG 2.2.1.3: a header with a reserved byte, a time and an identifier, and one block for each answer.
    private const int ConversationHeaderLength = 22;
    private const int ConversationBlockLength = 5;
    private const int MaxConversationIndexLength = ConversationHeaderLength + 1000 * ConversationBlockLength;

    private static void ApplyThreading(EmailDocument original, EmailDocument draft, int maximum, List<EmailDiagnostic> diagnostics) {
        string? parent = MessageId(original.MessageId ?? MimeHeaderParser.GetValue(original.Headers, "Message-ID"));
        draft.MessageMetadata.InReplyToId = parent;
        string? references = original.MessageMetadata.InternetReferences ?? MimeHeaderParser.GetValue(original.Headers, "References");
        if (string.IsNullOrWhiteSpace(references)) {
            references = MessageId(original.MessageMetadata.InReplyToId ?? MimeHeaderParser.GetValue(original.Headers, "In-Reply-To"));
        }
        var ids = new List<string>();
        var seen = new HashSet<string>(StringComparer.Ordinal);
        if (references != null) {
            if (references.Length > MaxReferencesCharacters) {
                // The first message names the conversation, and the last ones are those the reader is most likely to have.
                ReadIds(references.Substring(0, MaxReferencesCharacters / 2), 1);
                ReadIds(references.Substring(references.Length - MaxReferencesCharacters / 2), int.MaxValue);
                diagnostics.Add(new EmailDiagnostic("EMAIL_COMPOSITION_REFERENCES_TRUNCATED", "References input exceeded 64 KiB; the first and the most recent identifiers were retained."));
            } else {
                ReadIds(references, int.MaxValue);
            }
        }
        if (parent != null) { ids.Remove(parent); ids.Add(parent); }
        if (ids.Count > maximum) {
            int first = maximum > 1 ? 1 : 0;
            ids.RemoveRange(first, ids.Count - maximum);
            diagnostics.Add(new EmailDiagnostic("EMAIL_COMPOSITION_REFERENCES_TRUNCATED", "References exceeded MaxReferences; the first and the most recent identifiers were retained."));
        }
        draft.MessageMetadata.InternetReferences = ids.Count == 0 ? null : string.Join(" ", ids);

        void ReadIds(string text, int count) {
            for (int start = text.IndexOf('<'); start >= 0 && count > 0; start = text.IndexOf('<', start + 1)) {
                int end = text.IndexOf('>', start + 1);
                if (end < 0) break;
                string? id = MessageId(text.Substring(start, end - start + 1));
                start = end;
                if (id == null || !seen.Add(id)) continue;
                ids.Add(id);
                count--;
            }
        }
    }

    /// <summary>Keeps an answer in the conversation Outlook shows. A message without a conversation index does not start one.</summary>
    private static void ApplyConversation(EmailDocument original, EmailDocument draft) {
        byte[]? index = original.MessageMetadata.ConversationIndex ?? MsgWriter.RetainedConversationIndex(original);
        if (index != null && index.Length >= ConversationHeaderLength && index.Length < MaxConversationIndexLength &&
            (index.Length - ConversationHeaderLength) % ConversationBlockLength == 0) {
            draft.MessageMetadata.ConversationIndex = AddConversationBlock(index, draft.Date!.Value, draft.From!.Address!);
        }
        string? topic = original.MessageMetadata.ConversationTopic;
        if (string.IsNullOrWhiteSpace(topic)) topic = MsgWriter.RetainedConversationTopic(original);
        if (!string.IsNullOrWhiteSpace(topic)) draft.MessageMetadata.ConversationTopic = topic;
    }

    private static byte[] AddConversationBlock(byte[] parent, DateTimeOffset date, string sender) {
        // The first byte is always 1. Exchange writes the upper 40 bits of a FILETIME after it. Outlook writes the upper 48 bits
        // of one instead, which also begin with 1.
        int first = parent[1] == 1 ? 1 : 0;
        long started = 0;
        for (int offset = first; offset < 6; offset++) started = started << 8 | parent[offset];
        started <<= first == 1 ? 24 : 16;
        long now = date.UtcDateTime.Year < 1601 ? 0 : date.UtcDateTime.ToFileTimeUtc();
        long elapsed = Math.Max(0, now - started);
        // The bits that are kept depend on whether the conversation is older than about 1.7 years.
        bool isLong = elapsed >> 49 != 0;
        uint delta = (uint)(elapsed >> (isLong ? 23 : 18)) & 0x7FFFFFFF;
        if (isLong) delta |= 0x80000000;
        var index = new byte[parent.Length + ConversationBlockLength];
        parent.CopyTo(index, 0);
        for (int offset = 0; offset < 4; offset++) index[parent.Length + offset] = (byte)(delta >> (24 - 8 * offset));
        // The last byte keeps two answers of the same moment apart. It depends on who answers, so a draft can be made again.
        int hash = 17;
        foreach (char character in sender) hash = unchecked(hash * 31 + char.ToLowerInvariant(character));
        index[index.Length - 1] = unchecked((byte)(hash ^ hash >> 8 ^ (int)(now >> 10)));
        return index;
    }

    private static string? MessageId(string? value) {
        if (string.IsNullOrWhiteSpace(value)) return null;
        string id = value!.Trim().Trim('<', '>');
        return id.Length > 0 && id.Length <= 998 && id.Contains("@") && id.All(character => character >= '!' && character <= '~' && character != '<' && character != '>')
            ? "<" + id + ">" : null;
    }
}
