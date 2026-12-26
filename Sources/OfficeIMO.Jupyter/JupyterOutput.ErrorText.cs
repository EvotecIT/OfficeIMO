using System.Text;

namespace OfficeIMO.Jupyter;

public sealed partial class JupyterOutput {
    internal string GetErrorText(int maxChars, out bool truncated, CancellationToken cancellationToken = default,
        bool preferTraceback = false) {
        var text = new StringBuilder(Math.Min(maxChars, 512));
        truncated = false;
        if (!preferTraceback) {
            AppendErrorSummary(text, maxChars, ref truncated, ignoreWhitespace: false);
            if (truncated) return text.ToString();
        }
        bool hasPreviousText = text.Length > 0;
        foreach (string line in GetTracebackLines(cancellationToken)) {
            if (hasPreviousText) AppendLimited(text, "\n", maxChars, ref truncated);
            AppendLimited(text, line, maxChars, ref truncated);
            hasPreviousText = true;
            if (truncated) break;
        }
        string projected = text.ToString();
        if (!preferTraceback || truncated || !string.IsNullOrWhiteSpace(projected)) return projected;
        text.Clear();
        AppendErrorSummary(text, maxChars, ref truncated, ignoreWhitespace: true);
        return text.ToString();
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

    private void AppendErrorSummary(StringBuilder text, int maxChars, ref bool truncated, bool ignoreWhitespace) {
        if (HasSummaryText(ErrorName, ignoreWhitespace)) AppendLimited(text, ErrorName!, maxChars, ref truncated);
        if (HasSummaryText(ErrorValue, ignoreWhitespace)) {
            if (text.Length > 0) AppendLimited(text, ": ", maxChars, ref truncated);
            AppendLimited(text, ErrorValue!, maxChars, ref truncated);
        }
    }

    private static bool HasSummaryText(string? value, bool ignoreWhitespace) =>
        ignoreWhitespace ? !string.IsNullOrWhiteSpace(value) : !string.IsNullOrEmpty(value);

    private static void AppendLimited(StringBuilder text, string value, int limit, ref bool truncated) {
        if (truncated) return;
        text.Append(JupyterJson.LimitText(value, limit - text.Length, out truncated));
    }
}
