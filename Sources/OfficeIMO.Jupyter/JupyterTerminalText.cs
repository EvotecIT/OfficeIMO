using System.Globalization;
using System.Text;

namespace OfficeIMO.Jupyter;

/// <summary>Turns text a program wrote to a terminal into the text the terminal ends up showing.</summary>
internal static class JupyterTerminalText {
    private static readonly char[] Controls = Enumerable.Range(0, 32).Select(static code => (char)code)
        .Where(static control => control is not ('\t' or '\n')).Append('\u007f').Append('\u009b').Append('\u009d').ToArray();

    /// <summary>
    /// Reads a stream output together with the outputs of the same stream that directly follow it, and leaves
    /// <paramref name="index"/> at the last of them. A kernel saves a stream in as many outputs as it was flushed, and a progress
    /// bar rewrites its line across them.
    /// </summary>
    internal static string ReadStream(IReadOnlyList<JupyterOutput> outputs, ref int index, int maxChars, out bool truncated) {
        string? name = outputs[index].Name;
        var text = new StringBuilder();
        truncated = false;
        for (; ; index++) {
            if (!truncated) text.Append(outputs[index].GetText(maxChars - text.Length, out truncated));
            if (index + 1 == outputs.Count || outputs[index + 1].Kind != JupyterOutputKind.Stream || outputs[index + 1].Name != name) break;
        }
        return Render(text.ToString());
    }

    /// <summary>
    /// Applies carriage returns, backspaces, column moves and line erasure within a line, and drops colors, links and every other
    /// control sequence. Text without control characters is returned as it is.
    /// </summary>
    internal static string Render(string text) {
        int index = text.IndexOfAny(Controls);
        if (index < 0) return text;
        int lineStart = index == 0 ? 0 : text.LastIndexOf('\n', index - 1) + 1;
        var output = new StringBuilder(text.Length).Append(text, 0, lineStart);
        // One entry per character, so that overwriting never leaves half of a surrogate pair.
        var line = new List<int>();
        int cursor = 0;
        index = lineStart;
        while (index < text.Length) {
            char character = text[index];
            switch (character) {
                case '\n' or '\v' or '\f':
                    EndLine();
                    output.Append('\n');
                    index++;
                    break;
                case '\r':
                    cursor = 0;
                    index++;
                    break;
                case '\b':
                    if (cursor > 0) cursor--;
                    index++;
                    break;
                case '\u001b' or '\u009b' or '\u009d':
                    index = SkipSequence(text, index, out char command, out int argument);
                    if (command == 'K') Erase(Math.Max(argument, 0));
                    else if (command == 'G') cursor = Math.Min(Math.Max(argument, 1) - 1, line.Count);
                    break;
                case < ' ' and not '\t' or '\u007f':
                    index++;
                    break;
                default:
                    int value = character;
                    index++;
                    if (char.IsHighSurrogate(character) && index < text.Length && char.IsLowSurrogate(text[index])) {
                        value = char.ConvertToUtf32(character, text[index++]);
                    }
                    if (cursor < line.Count) line[cursor] = value;
                    else line.Add(value);
                    cursor++;
                    break;
            }
        }

        EndLine();
        return output.ToString();

        void Erase(int mode) {
            if (mode is 0 or 2 && cursor < line.Count) line.RemoveRange(cursor, line.Count - cursor);
            if (mode is 1 or 2) {
                for (int column = 0; column < line.Count && column <= cursor; column++) line[column] = ' ';
            }
        }

        void EndLine() {
            foreach (int value in line) {
                if (value > char.MaxValue) output.Append(char.ConvertFromUtf32(value));
                else output.Append((char)value);
            }
            line.Clear();
            cursor = 0;
        }
    }

    // Returns the position after the sequence, with the command letter and number of a control sequence that has one or none.
    private static int SkipSequence(string text, int start, out char command, out int argument) {
        command = '\0';
        argument = -1;
        int index = start + 1;
        char kind = text[start] switch { '\u009b' => '[', '\u009d' => ']', _ => index < text.Length ? text[index++] : '\0' };
        if (kind == '[') {
            int parameters = index;
            while (index < text.Length && text[index] is >= '0' and <= '?') index++;
            int end = index;
            while (index < text.Length && text[index] is >= ' ' and <= '/') index++;
            if (index == text.Length || text[index] is < '@' or > '~') return index;
            if (end == index && (end == parameters
                || int.TryParse(text.Substring(parameters, Math.Min(end - parameters, 10)), NumberStyles.None, CultureInfo.InvariantCulture, out argument))) {
                command = text[index];
            }
            return index + 1;
        }

        if (kind is ']' or 'P' or 'X' or '^' or '_') {
            // A string such as a window title or a link target runs to its terminator. Without one, only the introducer goes.
            for (int end = index; end < text.Length && text[end] != '\n'; end++) {
                if (text[end] is '\a' or '\u009c') return end + 1;
                // Another introducer means this one has no terminator, which also keeps the search linear.
                if (text[end] is '\u009b' or '\u009d') return index;
                if (text[end] == '\u001b') return end + 1 < text.Length && text[end + 1] == '\\' ? end + 2 : index;
            }
            return index;
        }

        if (kind is >= ' ' and <= '/') {
            while (index < text.Length && text[index] is >= ' ' and <= '/') index++;
            return index < text.Length && text[index] is >= '0' and <= '~' ? index + 1 : index;
        }
        // A two-character sequence, or an escape on its own.
        return kind is >= '0' and <= '~' ? index : start + 1;
    }
}
