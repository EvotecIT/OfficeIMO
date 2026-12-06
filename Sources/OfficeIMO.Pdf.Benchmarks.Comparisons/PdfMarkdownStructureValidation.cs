#if !NETFRAMEWORK
using System.Text;
using System.Text.RegularExpressions;

namespace OfficeIMO.Pdf.Benchmarks.Comparisons;

/// <summary>
/// How much of a generated report's structure a Markdown export recovered. Each count is matched one-to-one against
/// the source. A page title is recovered when an ATX heading has exactly its text. A narrative is recovered when the
/// paragraph text (lines outside headings and tables) holds it, and it stands alone when one paragraph block has exactly
/// its text. A table row is recovered when one pipe-table row has exactly its cells, whitespace inside a cell collapsed;
/// a header row is in place when it is the header line of its pipe table. Headings and paragraphs are compared without
/// case, punctuation and whitespace; cells are compared exactly.
/// </summary>
internal sealed record PdfMarkdownStructureScore(
    int PageCount,
    int Headings,
    int Paragraphs,
    int SeparateParagraphs,
    int Rows,
    int HeaderLines,
    int ExpectedParagraphs,
    int ExpectedRows) {
    /// <summary>
    /// Every title as a heading, every narrative in paragraph text and every table row with its exact cells. Paragraph
    /// boundaries and header-line placement are reported but not required: producers set the narratives close enough
    /// together that joining them is a reasonable reading, and an empty header line still keeps every row.
    /// </summary>
    internal bool IsEquivalent => Headings == PageCount && Paragraphs == ExpectedParagraphs && Rows == ExpectedRows;

    internal string Describe() =>
        $"headings {Headings}/{PageCount}, narratives {Paragraphs}/{ExpectedParagraphs} ({SeparateParagraphs} as their own paragraph), table rows {Rows}/{ExpectedRows}, header rows as table headers {HeaderLines}/{PageCount}";
}

internal static partial class PdfMarkdownStructureValidation {
    internal static PdfMarkdownStructureScore Score(string markdown, PdfBenchmarkScenario scenario) {
        var headings = new List<string>();
        var paragraphs = new List<string>();
        var rows = new List<string>();
        var headerLines = new List<string>();
        var paragraph = new StringBuilder();
        string? pendingTableLine = null;
        bool inTable = false;

        void FlushParagraph() {
            if (paragraph.Length > 0) paragraphs.Add(PdfBenchmarkValidation.Normalize(paragraph.ToString()));
            paragraph.Clear();
        }

        foreach (string rawLine in markdown.Replace("\r\n", "\n", StringComparison.Ordinal).Split('\n')) {
            string line = rawLine.Trim();
            if (line.StartsWith('|')) {
                FlushParagraph();
                string[] cells = Cells(line);
                if (cells.All(static cell => DelimiterCell().IsMatch(cell))) {
                    // The line above a delimiter row is the table's header line.
                    if (pendingTableLine != null && !inTable) headerLines.Add(pendingTableLine);
                    inTable = true;
                    continue;
                }
                if (pendingTableLine != null) rows.Add(pendingTableLine);
                pendingTableLine = Key(cells);
                continue;
            }

            if (pendingTableLine != null) rows.Add(pendingTableLine);
            pendingTableLine = null;
            inTable = false;
            Match heading = Heading().Match(line);
            if (heading.Success) {
                FlushParagraph();
                headings.Add(PdfBenchmarkValidation.Normalize(heading.Groups[1].Value));
            } else if (line.Length == 0 || line == "---" || line.StartsWith("![", StringComparison.Ordinal)) {
                FlushParagraph();
            } else {
                paragraph.Append(line).Append(' ');
            }
        }
        if (pendingTableLine != null) rows.Add(pendingTableLine);
        FlushParagraph();

        var expectedTitles = new List<string>();
        var expectedParagraphs = new List<string>();
        var expectedRows = new List<string>();
        var expectedHeaders = new List<string>();
        for (int page = 1; page <= scenario.PageCount; page++) {
            expectedTitles.Add(PdfBenchmarkValidation.Normalize(scenario.PageTitle(page)));
            for (int index = 0; index < scenario.ParagraphsPerPage; index++) {
                expectedParagraphs.Add(PdfBenchmarkValidation.Normalize(scenario.Narrative(page, index)));
            }
            IReadOnlyList<string[]> tableRows = scenario.TableRows(page);
            expectedHeaders.Add(Key(tableRows[0]));
            expectedRows.AddRange(tableRows.Select(static row => Key(row)));
        }

        // A header line stays in the row list as well, so rows are matched against that list alone: adding the header
        // lines again would let one page's repeated header stand in for a header another page lost.
        return new PdfMarkdownStructureScore(
            scenario.PageCount,
            Matched(expectedTitles, headings),
            Contained(expectedParagraphs, string.Concat(paragraphs)),
            Matched(expectedParagraphs, paragraphs),
            Matched(expectedRows, rows),
            Matched(expectedHeaders, headerLines),
            expectedParagraphs.Count,
            expectedRows.Count);
    }

    internal static void Validate(string markdown, PdfBenchmarkScenario scenario, string context) {
        PdfMarkdownStructureScore score = Score(markdown, scenario);
        if (!score.IsEquivalent) {
            throw new InvalidDataException($"{context} recovered {score.Describe()}.");
        }
    }

    private static int Matched(IEnumerable<string> expected, IEnumerable<string> actual) {
        var available = new Dictionary<string, int>(StringComparer.Ordinal);
        foreach (string value in actual) available[value] = available.TryGetValue(value, out int count) ? count + 1 : 1;
        int matched = 0;
        foreach (string value in expected) {
            if (available.TryGetValue(value, out int count) && count > 0) {
                available[value] = count - 1;
                matched++;
            }
        }

        return matched;
    }

    private static int Contained(IEnumerable<string> expected, string text) {
        var required = new Dictionary<string, int>(StringComparer.Ordinal);
        foreach (string value in expected) required[value] = required.TryGetValue(value, out int count) ? count + 1 : 1;
        int matched = 0;
        foreach (KeyValuePair<string, int> value in required) {
            int found = 0;
            for (int offset = text.IndexOf(value.Key, StringComparison.Ordinal); offset >= 0 && found < value.Value;
                 offset = text.IndexOf(value.Key, offset + value.Key.Length, StringComparison.Ordinal)) {
                found++;
            }
            matched += found;
        }

        return matched;
    }

    private static string[] Cells(string line) {
        string body = line.Trim();
        if (body.StartsWith('|')) body = body[1..];
        if (body.EndsWith('|') && !body.EndsWith("\\|", StringComparison.Ordinal)) body = body[..^1];
        return EscapedPipeSplit().Split(body).Select(static cell => cell.Replace("\\|", "|", StringComparison.Ordinal)).ToArray();
    }

    private static string Key(IEnumerable<string> cells) {
        string[] normalized = cells.Select(static cell =>
            string.Join(" ", (cell ?? string.Empty).Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries))).ToArray();
        return string.Join("\u001f", normalized);
    }

    [GeneratedRegex(@"^#{1,6}\s+(.*?)\s*#*$")]
    private static partial Regex Heading();

    [GeneratedRegex(@"^\s*:?-{3,}:?\s*$")]
    private static partial Regex DelimiterCell();

    [GeneratedRegex(@"(?<!\\)\|")]
    private static partial Regex EscapedPipeSplit();
}
#endif
