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
        if (hasTraceback && ContainsErrorSummary(traceback, cancellationToken)) return traceback;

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

    private bool ContainsErrorSummary(string traceback, CancellationToken cancellationToken) {
        string name = JupyterTerminalText.Render(ErrorName ?? string.Empty).Trim();
        string value = JupyterTerminalText.Render(ErrorValue ?? string.Empty).TrimEnd();
        if (traceback.IndexOf(name, StringComparison.OrdinalIgnoreCase) < 0) return false;
        if (value.Length == 0) return true;
        // The message stands on its own lines or after a label such as "ValueError: ", not somewhere inside the listed code.
        if (value.Length > traceback.Length) return false;
        // For each prefix of the message, the length of its longest proper prefix that is also its suffix. Repetitive messages
        // are then found in one pass over the traceback.
        var borders = new int[value.Length];
        for (int index = 1, matched = 0; index < value.Length; index++) {
            while (matched > 0 && value[index] != value[matched]) matched = borders[matched - 1];
            if (value[index] == value[matched]) matched++;
            borders[index] = matched;
        }
        for (int index = 0, matched = 0; index < traceback.Length; index++) {
            if ((index & 4095) == 0) cancellationToken.ThrowIfCancellationRequested();
            while (matched > 0 && (matched == value.Length || traceback[index] != value[matched])) matched = borders[matched - 1];
            if (traceback[index] == value[matched]) matched++;
            if (matched < value.Length) continue;
            int end = index + 1, start = end - value.Length;
            bool starts = start == 0 || traceback[start - 1] == '\n' || start > 1 && traceback[start - 1] == ' ' && traceback[start - 2] == ':';
            while (end < traceback.Length && (traceback[end] == ' ' || traceback[end] == '\t')) end++;
            if (starts && (end == traceback.Length || traceback[end] == '\n')) return true;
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
