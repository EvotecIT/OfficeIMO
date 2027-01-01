using System.Globalization;
using System.Text;

namespace OfficeIMO.Reporting.Model;

internal sealed partial class ReportTextItem {
    internal bool InterpretInlineHtml { get; init; }

    private readonly record struct InlineStyle(bool Bold, bool Italic, bool Underline, int? Color);

    // Report fields contain a restricted inline language. No URL, resource,
    // script, style sheet or unrecognized attribute is passed on to an exporter.
    private (string Text, IReadOnlyList<PlacedReportTextRun> Runs) InterpretField(string value, int? color,
        ReportScope scope, CancellationToken token) {
        const int maxDepth = 32;
        var runs = new List<PlacedReportTextRun>();
        var text = new StringBuilder();
        var parents = new Stack<(string Tag, InlineStyle Style)>();
        var style = new InlineStyle(_bold, false, false, color);
        bool paragraphBreak = false;
        int offset = 0;
        scope.SpendWork(value.Length);
        while (offset < value.Length) {
            token.ThrowIfCancellationRequested();
            if (value[offset] != '<') {
                int next = value.IndexOf('<', offset);
                if (next < 0) next = value.Length;
                if (value.IndexOf('&', offset, next - offset) >= 0) throw Unsupported();
                if (paragraphBreak && text.Length != 0 && text[text.Length - 1] != '\n') Add("\n");
                paragraphBreak = false;
                Add(value.Substring(offset, next - offset));
                offset = next;
                continue;
            }

            int end = value.IndexOf('>', offset + 1, Math.Min(64, value.Length - offset - 1));
            if (end < 0) throw Unsupported();
            string tag = value.Substring(offset + 1, end - offset - 1).ToLowerInvariant();
            offset = end + 1;
            if (tag is "br" or "br/" or "br /") {
                paragraphBreak = false;
                Add("\n");
                continue;
            }
            if (tag.StartsWith("/", StringComparison.Ordinal)) {
                if (parents.Count == 0) throw Unsupported();
                var parent = parents.Pop();
                if (parent.Tag != tag.Substring(1)) throw Unsupported();
                if (parent.Tag is "div" or "p" or "tr") paragraphBreak = true;
                style = parent.Style;
                continue;
            }
            if (parents.Count >= maxDepth) throw Unsupported();
            var previous = style;
            switch (tag) {
                case "b":
                case "strong": style = style with { Bold = true }; break;
                case "i": style = style with { Italic = true }; break;
                case "u": style = style with { Underline = true }; break;
                case "span":
                case "html":
                case "body": break;
                case "div":
                case "p":
                case "tr": paragraphBreak = true; break;
                default:
                    if (!tag.StartsWith("font color=", StringComparison.Ordinal)) throw Unsupported();
                    string ink = tag.Substring("font color=".Length);
                    if (ink.Length == 9 && (ink[0] is '"' or '\'') && ink[8] == ink[0]) ink = ink.Substring(1, 7);
                    if (ink.Length != 7 || ink[0] != '#' || !int.TryParse(ink.Substring(1), NumberStyles.AllowHexSpecifier,
                        CultureInfo.InvariantCulture, out int rgb)) throw Unsupported();
                    tag = "font";
                    style = style with { Color = rgb };
                    break;
            }
            parents.Push((tag, previous));
        }
        if (parents.Count != 0) throw Unsupported();
        return (text.ToString(), runs);

        void Add(string part) {
            if (runs.Count >= 1024) throw Unsupported();
            text.Append(part);
            runs.Add(new PlacedReportTextRun(part, style.Bold, style.Color, style.Italic, style.Underline));
        }

        static ReportException Unsupported() => new("REPORT_HTML_FIELD_UNSUPPORTED", "Textbox",
            "The field contains unsupported or unbalanced markup, or exceeds the nesting or run limit.");
    }
}
