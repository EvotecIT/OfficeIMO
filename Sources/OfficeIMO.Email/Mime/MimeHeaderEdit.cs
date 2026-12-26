namespace OfficeIMO.Email;

/// <summary>
/// Changes header fields in the stored bytes of a message. Only the header block at the start changes, so a signature over the
/// message content stays valid.
/// </summary>
internal static class MimeHeaderEdit {
    /// <summary>Removes every field with one of the names and adds the new fields at the end of the header block.</summary>
    /// <returns>The changed message, or null when its header block cannot be edited reliably.</returns>
    internal static byte[]? Apply(byte[] message, ISet<string> names, IReadOnlyCollection<EmailHeader> added) {
        using var output = new MemoryStream(message.Length + 256);
        int position = message.Length >= 3 && message[0] == 0xef && message[1] == 0xbb && message[2] == 0xbf ? 3 : 0;
        output.Write(message, 0, position);
        bool removing = false;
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
                return HoldsOnly(edited, names, added) ? edited : null;
            }
            if (message[position] != ' ' && message[position] != '\t') {
                int colon = Array.IndexOf(message, (byte)':', position, lineEnd - position);
                removing = colon > position && names.Contains(Encoding.ASCII.GetString(message, position, colon - position).Trim());
            }
            if (!removing) output.Write(message, position, newline + 1 - position);
            position = newline + 1;
        }
        return null;
    }

    /// <summary>Reads the fields at the start of a message.</summary>
    internal static List<EmailHeader> Read(byte[] message) {
        var headers = new List<EmailHeader>();
        MimeHeaderParser.Parse(message, 0, message.Length, EmailLoadOptions.Defaults, headers, new List<EmailDiagnostic>(), "message");
        return headers;
    }

    // The reader is more lenient than the edit, so it has the last word on what the message now says.
    private static bool HoldsOnly(byte[] edited, ISet<string> names, IReadOnlyCollection<EmailHeader> added) =>
        Read(edited).Where(field => names.Contains(field.Name.Trim())).Select(static field => (field.Name, field.Value))
            .SequenceEqual(added.Select(static field => (field.Name, field.Value)));
}
