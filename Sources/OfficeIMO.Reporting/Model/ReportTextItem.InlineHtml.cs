using System.Text;

namespace OfficeIMO.Reporting.Model;

internal sealed partial class ReportTextItem {
    internal bool InterpretInlineHtml { get; init; }

    // Only the literal, bold and line-break subset. No document parser, resource loading or raw markup output.
    private (string Text, IReadOnlyList<PlacedReportTextRun> Runs) InterpretField(string value, int? color,
        ReportScope scope, CancellationToken token) {
        var runs = new List<PlacedReportTextRun>();
        var text = new StringBuilder();
        bool bold = false;
        int offset = 0;
        scope.SpendWork(value.Length);
        while (offset < value.Length) {
            token.ThrowIfCancellationRequested();
            if (value[offset] == '<') {
                int end = value.IndexOf('>', offset + 1);
                if (end < 0 || end - offset > 3) throw Unsupported();
                switch (value.Substring(offset, end - offset + 1).ToLowerInvariant()) {
                    case "<br>": Add("\n"); break;
                    case "<b>" when !bold: bold = true; break;
                    case "</b>" when bold: bold = false; break;
                    default: throw Unsupported();
                }
                offset = end + 1;
            } else {
                int next = value.IndexOf('<', offset);
                if (next < 0) next = value.Length;
                string literal = value.Substring(offset, next - offset);
                if (literal.Contains('&')) throw Unsupported();
                Add(literal);
                offset = next;
            }
        }
        if (bold) throw Unsupported();
        return (text.ToString(), runs);

        void Add(string part) {
            if (runs.Count >= 1024) throw Unsupported();
            text.Append(part);
            runs.Add(new PlacedReportTextRun(part, _bold || bold, color));
        }

        static ReportException Unsupported() => new("REPORT_HTML_FIELD_UNSUPPORTED", "Textbox",
            "The field requires plain text with balanced bold tags and line breaks, within the run limit.");
    }
}
