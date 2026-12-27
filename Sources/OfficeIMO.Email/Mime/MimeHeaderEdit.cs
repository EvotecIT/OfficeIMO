namespace OfficeIMO.Email;

/// <summary>
/// Changes header fields in the stored bytes of a message. Only the header block at the start changes, so a signature over the
/// message content stays valid.
/// </summary>
internal static class MimeHeaderEdit {
    // The message was already read under the header limits of its load options, so its size is the only bound left.
    private static readonly EmailLoadOptions AcceptedMessage = new() { MaxHeaderBytes = int.MaxValue, MaxHeaderCount = int.MaxValue };

    /// <summary>Removes some of the fields that <see cref="Read"/> returned and adds new ones at the end of the header block.</summary>
    /// <returns>The changed message, or null when its header block cannot be edited reliably.</returns>
    internal static byte[]? Apply(byte[] message, IReadOnlyList<EmailHeader> stored, ISet<EmailHeader> removed, IReadOnlyCollection<EmailHeader> added) {
        using var output = new MemoryStream(message.Length + 256);
        int position = message.Length >= 3 && message[0] == 0xef && message[1] == 0xbb && message[2] == 0xbf ? 3 : 0;
        output.Write(message, 0, position);
        bool removing = false;
        int next = 0;
        while (position < message.Length) {
            int newline = Array.IndexOf(message, (byte)'\n', position);
            if (newline < 0) return null;
            int lineEnd = newline > position && message[newline - 1] == '\r' ? newline - 1 : newline;
            // A lone carriage return can end a line for one reader and not for another.
            if (Array.IndexOf(message, (byte)'\r', position, lineEnd - position) >= 0) return null;
            if (lineEnd == position) {
                string lineEnding = lineEnd == newline ? "\n" : "\r\n";
                foreach (EmailHeader field in added) {
                    byte[] line = Encoding.UTF8.GetBytes(string.Concat(field.Name, ": ", field.Value, lineEnding));
                    output.Write(line, 0, line.Length);
                }
                output.Write(message, position, message.Length - position);
                byte[] edited = output.ToArray();
                return Holds(edited, stored.Where(field => !removed.Contains(field)).Concat(added)) ? edited : null;
            }
            if (message[position] != ' ' && message[position] != '\t') {
                int colon = Array.IndexOf(message, (byte)':', position, lineEnd - position);
                removing = colon > position && next < stored.Count && removed.Contains(stored[next++]);
            }
            if (!removing) output.Write(message, position, newline + 1 - position);
            position = newline + 1;
        }
        return null;
    }

    /// <summary>Reads the fields at the start of a message that was accepted before.</summary>
    internal static List<EmailHeader> Read(byte[] message) {
        var headers = new List<EmailHeader>();
        MimeHeaderParser.Parse(message, 0, message.Length, AcceptedMessage, headers, new List<EmailDiagnostic>(), "message");
        return headers;
    }

    // The reader is more lenient than the edit, so it has the last word on what the message now says.
    private static bool Holds(byte[] edited, IEnumerable<EmailHeader> expected) =>
        Read(edited).Select(static field => (field.Name, field.Value)).SequenceEqual(expected.Select(static field => (field.Name, field.Value)));
}
