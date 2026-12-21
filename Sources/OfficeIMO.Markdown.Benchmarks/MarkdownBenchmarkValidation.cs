using Markdig;
using OfficeIMO.Benchmarks;
using System.Text.RegularExpressions;

namespace OfficeIMO.Markdown.Benchmarks;

internal static class MarkdownBenchmarkValidation {
    private static readonly MarkdownPipeline MarkdigCommonMarkPipeline = new MarkdownPipelineBuilder().Build();

    internal static void AssertCommonMarkEquivalent(
        string corpusName,
        string markdown,
        MarkdownLoadOptions officeOptions,
        MarkdownHtmlExportOptions officeHtmlOptions) {
        string officeHtml = NormalizeHtml(MarkdownBenchmarkParsing.ParseSemantic(markdown, officeOptions).ToHtml(officeHtmlOptions));
        string markdigHtml = NormalizeHtml(Markdig.Markdown.ToHtml(markdown, MarkdigCommonMarkPipeline));
        if (string.Equals(officeHtml, markdigHtml, StringComparison.Ordinal)) {
            return;
        }

        int difference = FindFirstDifference(officeHtml, markdigHtml);
        throw new InvalidOperationException(
            $"CommonMark output differs for corpus '{corpusName}' at character {difference}. " +
            $"OfficeIMO length: {officeHtml.Length}; Markdig length: {markdigHtml.Length}. " +
            $"OfficeIMO: '{GetDifferenceWindow(officeHtml, difference)}'; " +
            $"Markdig: '{GetDifferenceWindow(markdigHtml, difference)}'.");
    }

    /// <summary>
    /// Checks the HTML the measured lanes produce for one corpus: after whitespace normalization every library must
    /// render the same CommonMark HTML as OfficeIMO. Records the result per library and throws on a mismatch.
    /// </summary>
    internal static void ValidateMeasuredLanes(
        string corpusName,
        string caseName,
        string officeHtml,
        params (string Library, string Html)[] others) {
        string office = NormalizeHtml(officeHtml);
        var failures = new List<string>();
        foreach ((string library, string html) in others) {
            string other = NormalizeHtml(html);
            string detail = $"CorpusName={corpusName}; normalized HTML characters OfficeIMO={office.Length}, {library}={other.Length}";
            if (office.Length > 0 && string.Equals(office, other, StringComparison.Ordinal)) {
                BenchmarkOutputValidationLog.Passed("OfficeIMO", detail + "; identical CommonMark HTML", caseName);
                BenchmarkOutputValidationLog.Passed(library, detail + "; identical CommonMark HTML", caseName);
                continue;
            }

            int difference = FindFirstDifference(office, other);
            string message = $"CommonMark output of the measured lanes differs for corpus '{corpusName}' at character {difference}. " +
                $"OfficeIMO: '{GetDifferenceWindow(office, difference)}'; {library}: '{GetDifferenceWindow(other, difference)}'.";
            BenchmarkOutputValidationLog.Failed("OfficeIMO", detail + "; " + message, caseName);
            BenchmarkOutputValidationLog.Failed(library, detail + "; " + message, caseName);
            failures.Add(message);
        }

        if (failures.Count > 0) throw new InvalidOperationException(string.Join(Environment.NewLine, failures));
    }

    internal static string NormalizeHtml(string html) {
        string normalized = html.Replace("\r\n", "\n")
            .Replace('\r', '\n')
            .Trim();
        normalized = Regex.Replace(normalized, ">\\n+<", "><");
        normalized = normalized.Replace("<br />", "<br>").Trim();
        return NormalizeCollapsibleWhitespace(normalized);
    }

    internal static MarkdownHtmlExportOptions CreateOfficeCommonMarkHtmlOptions() => new MarkdownHtmlExportOptions {
        AutoHeadingIdentifiers = false,
        ArticleClass = null
    };

    private static string NormalizeCollapsibleWhitespace(string html) {
        string[] segments = Regex.Split(html, "(<pre(?:\\s[^>]*)?>.*?</pre>)", RegexOptions.IgnoreCase | RegexOptions.Singleline);
        for (int index = 0; index < segments.Length; index += 2) {
            segments[index] = Regex.Replace(segments[index], "\\s+", " ");
            segments[index] = Regex.Replace(segments[index], "(<(?:p|li|h[1-6]|td|th|blockquote)(?:\\s[^>]*)?>) ", "$1", RegexOptions.IgnoreCase);
            segments[index] = Regex.Replace(segments[index], " </(p|li|h[1-6]|td|th|blockquote)>", "</$1>", RegexOptions.IgnoreCase);
            segments[index] = Regex.Replace(segments[index], " (?=<(?:article|blockquote|div|h[1-6]|ol|p|table|ul)(?:\\s|>))", string.Empty, RegexOptions.IgnoreCase);
        }

        return string.Concat(segments).Trim();
    }

    internal static string DescribeDifference(string officeHtml, string otherHtml, string library) {
        int difference = FindFirstDifference(officeHtml, otherHtml);
        return $"At character {difference}, OfficeIMO: '{GetDifferenceWindow(officeHtml, difference)}'; " +
            $"{library}: '{GetDifferenceWindow(otherHtml, difference)}'.";
    }

    private static int FindFirstDifference(string left, string right) {
        int sharedLength = Math.Min(left.Length, right.Length);
        for (int index = 0; index < sharedLength; index++) {
            if (left[index] != right[index]) {
                return index;
            }
        }

        return sharedLength;
    }

    private static string GetDifferenceWindow(string value, int difference) {
        int start = Math.Max(0, difference - 30);
        int length = Math.Min(120, value.Length - start);
        return value.Substring(start, length).Replace("\n", "\\n");
    }
}
