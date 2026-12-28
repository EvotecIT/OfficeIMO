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
        if (hasTraceback && ContainsErrorSummary(traceback)) return traceback;

        text.Clear();
        truncated = false;
        if (!string.IsNullOrWhiteSpace(ErrorName)) AppendLimited(text, ErrorName!, maxChars, ref truncated);
        if (!string.IsNullOrWhiteSpace(ErrorValue)) {
            if (text.Length > 0) AppendLimited(text, ": ", maxChars, ref truncated);
            AppendLimited(text, ErrorValue!, maxChars, ref truncated);
        }
        if (hasTraceback) AppendTraceback(text, maxChars, ref truncated, cancellationToken);
        return JupyterTerminalText.Render(text.ToString());
    }

    private bool ContainsErrorSummary(string traceback) {
        string name = JupyterTerminalText.Render(ErrorName ?? string.Empty).Trim();
        string value = JupyterTerminalText.Render(ErrorValue ?? string.Empty).Trim();
        if (traceback.IndexOf(name, StringComparison.OrdinalIgnoreCase) < 0) return false;
        if (value.Length == 0) return true;
        // The message stands on its own lines or after a label such as "ValueError: ", not somewhere inside the listed code.
        for (int start = 0; (start = traceback.IndexOf(value, start, StringComparison.Ordinal)) >= 0; start++) {
            int end = start + value.Length;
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
