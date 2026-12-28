using System.Text;

namespace OfficeIMO.Jupyter;

public sealed partial class JupyterOutput {
    /// <summary>
    /// The error as its cell shows it: the traceback, after the error name and message when the traceback doesn't contain them.
    /// The text is free of terminal control sequences.
    /// </summary>
    internal string GetErrorText(int maxChars, out bool truncated, CancellationToken cancellationToken = default) {
        var text = new StringBuilder(Math.Min(maxChars, 512));
        truncated = false;
        AppendTraceback(text, maxChars, ref truncated, cancellationToken);
        string traceback = JupyterTerminalText.Render(text.ToString());
        bool hasTraceback = !string.IsNullOrWhiteSpace(traceback);
        if (hasTraceback && ContainsErrorSummary(traceback, maxChars, cancellationToken)) return traceback;

        text.Clear();
        // A limit reached before any visible traceback text still left content out.
        bool omittedTraceback = truncated && !hasTraceback;
        truncated = false;
        if (!string.IsNullOrWhiteSpace(ErrorName)) AppendLimited(text, ErrorName!, maxChars, ref truncated);
        if (!string.IsNullOrWhiteSpace(ErrorValue)) {
            if (text.Length > 0) AppendLimited(text, ": ", maxChars, ref truncated);
            AppendLimited(text, ErrorValue!, maxChars, ref truncated);
        }
        if (hasTraceback) AppendTraceback(text, maxChars, ref truncated, cancellationToken);
        truncated |= omittedTraceback;
        return JupyterTerminalText.Render(text.ToString());
    }

    private bool ContainsErrorSummary(string traceback, int maxChars, CancellationToken cancellationToken) {
        // The traceback is no longer than the limit. Colors and trailing spaces, which are removed, can make a name or message
        // longer than that, but one far beyond the limit isn't read at all.
        long maxLength = Math.Max(1024, maxChars * 8L);
        if (ErrorName?.Length > maxLength || ErrorValue?.Length > maxLength) return false;
        string name = JupyterTerminalText.Render(ErrorName ?? string.Empty).Trim();
        string value = JupyterTerminalText.Render(ErrorValue ?? string.Empty).TrimEnd();
        if (!Find(traceback.ToUpperInvariant(), name.ToUpperInvariant(), static (_, _) => true, cancellationToken)) return false;
        // The message stands on its own lines or after a label such as "ValueError: ", not somewhere inside the listed code.
        return Find(traceback, value, (start, end) => {
            while (end < traceback.Length && traceback[end] is ' ' or '\t') end++;
            if (end < traceback.Length && traceback[end] != '\n') return false;
            if (start == 0 || traceback[start - 1] == '\n') return true;
            int label = start;
            while (label > 0 && traceback[label - 1] is ' ' or '\t') label--;
            return label < start && label > 0 && traceback[label - 1] == ':';
        }, cancellationToken);
    }

    // Looks for an accepted occurrence of the value, given its start and end, in one pass over the text even when both are repetitive.
    private static bool Find(string text, string value, Func<int, int, bool> accept, CancellationToken cancellationToken) {
        if (value.Length == 0) return true;
        if (value.Length > text.Length) return false;
        // For each prefix of the value, the length of its longest proper prefix that is also its suffix.
        var borders = new int[value.Length];
        for (int index = 1, matched = 0; index < value.Length; index++) {
            if ((index & 4095) == 0) cancellationToken.ThrowIfCancellationRequested();
            while (matched > 0 && value[index] != value[matched]) matched = borders[matched - 1];
            if (value[index] == value[matched]) matched++;
            borders[index] = matched;
        }
        for (int index = 0, matched = 0; index < text.Length; index++) {
            if ((index & 4095) == 0) cancellationToken.ThrowIfCancellationRequested();
            while (matched > 0 && (matched == value.Length || text[index] != value[matched])) matched = borders[matched - 1];
            if (text[index] == value[matched]) matched++;
            if (matched == value.Length && accept(index + 1 - value.Length, index + 1)) return true;
        }
        return false;
    }

    private void AppendTraceback(StringBuilder text, int maxChars, ref bool truncated, CancellationToken cancellationToken) {
        bool hasPreviousText = text.Length > 0;
        foreach (string line in GetTracebackLines(cancellationToken)) {
            if (hasPreviousText) AppendLimited(text, "\n", maxChars, ref truncated);
            AppendLimited(text, line, maxChars, ref truncated);
            hasPreviousText = true;
            if (truncated) break;
        }
    }

    private IEnumerable<string> GetTracebackLines(CancellationToken cancellationToken) {
        if (_tracebackLines != null) {
            foreach (string line in _tracebackLines) {
                cancellationToken.ThrowIfCancellationRequested();
                yield return line;
            }
        } else if (_traceback.ValueKind == JsonValueKind.Array) {
            foreach (JsonElement line in _traceback.EnumerateArray()) {
                cancellationToken.ThrowIfCancellationRequested();
                if (line.ValueKind == JsonValueKind.String) yield return JupyterJson.Text(line);
            }
        }
    }

    private static void AppendLimited(StringBuilder text, string value, int limit, ref bool truncated) {
        if (truncated) return;
        text.Append(JupyterJson.LimitText(value, limit - text.Length, out truncated));
    }
}
