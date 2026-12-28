using System.Globalization;
using System.Text;

namespace OfficeIMO.Jupyter;

/// <summary>Turns text a program wrote to a terminal into the text the terminal ends up showing.</summary>
internal static class JupyterTerminalText {
    // Column moves and prefix erasure reach no further than a wide terminal row, so that no short sequence causes much work.
    private const int MaxColumns = 240;
    private const int MaxPadding = 1024 * 1024;
    private const int TabFill = -1;
    private static readonly char[] Controls = Enumerable.Range(0, 32).Select(static code => (char)code)
        .Where(static control => control is not ('\t' or '\n'))
        .Concat(new[] { '\u007f', '\u0090', '\u0098', '\u009b', '\u009c', '\u009d', '\u009e', '\u009f' }).ToArray();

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
        // One entry per column, so that overwriting never leaves half of a surrogate pair. A tab fills the columns it spans.
        var line = new List<int>();
        int cursor = 0;
        int padding = 0;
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
                case '\u001b' or '\u0090' or '\u0098' or '\u009b' or '\u009d' or '\u009e' or '\u009f':
                    index = SkipSequence(text, index, out char command, out int argument);
                    if (command == 'K') Erase(Math.Max(argument, 0));
                    else if (command == 'G') cursor = Math.Min(Math.Max(argument, 1) - 1, Math.Max(line.Count, MaxColumns));
                    break;
                case '\t':
                    // Over existing text a tab only moves.
                    bool extends = cursor >= line.Count;
                    if (extends) Write('\t');
                    // Writing moves the cursor back once the padding is used up, so the stop is found afterwards.
                    int stop = (cursor / 8 + 1) * 8;
                    while (extends && line.Count < stop) line.Add(TabFill);
                    cursor = stop;
                    index++;
                    break;
                case < ' ' or '\u007f' or '\u009c':
                    index++;
                    break;
                default:
                    int value = character;
                    index++;
                    if (char.IsHighSurrogate(character) && index < text.Length && char.IsLowSurrogate(text[index])) {
                        value = char.ConvertToUtf32(character, text[index++]);
                    }
                    Write(value);
                    cursor++;
                    break;
            }
        }

        EndLine();
        return output.ToString();

        void Write(int value) {
            for (; line.Count < cursor && padding < MaxPadding; padding++) line.Add(' ');
            cursor = Math.Min(cursor, line.Count);
            if (cursor < line.Count) line[cursor] = value;
            else line.Add(value);
        }

        void Erase(int mode) {
            if (mode == 0 && cursor < line.Count) line.RemoveRange(cursor, line.Count - cursor);
            if (mode == 1) {
                for (int column = Math.Max(0, cursor - MaxColumns + 1); column < line.Count && column <= cursor; column++) line[column] = ' ';
            }
            if (mode == 2) {
                line.Clear();
                cursor = Math.Min(cursor, MaxColumns);
            }
        }

        void EndLine() {
            for (int column = 0; column < line.Count; column++) {
                int value = line[column];
                if (value == '\t') {
                    // The tab stays when nothing was written into its columns.
                    int stop = (column / 8 + 1) * 8, fill = column + 1;
                    while (fill < stop && fill < line.Count && line[fill] == TabFill) fill++;
                    if (fill == stop) column = stop - 1;
                    else value = ' ';
                }
                if (value > char.MaxValue) output.Append(char.ConvertFromUtf32(value));
                else output.Append(value == TabFill ? ' ' : (char)value);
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
        char kind = text[start] switch {
            '\u0090' => 'P', '\u0098' => 'X', '\u009b' => '[', '\u009d' => ']', '\u009e' => '^', '\u009f' => '_',
            _ => index < text.Length ? text[index++] : '\0'
        };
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
            for (int end = index; end < text.Length; end++) {
                if (text[end] is '\a' or '\u009c') return end + 1;
                // Another introducer means this one has no terminator, which also keeps the search linear.
                if (text[end] is '\u0090' or '\u0098' or '\u009b' or '\u009d' or '\u009e' or '\u009f') return index;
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
