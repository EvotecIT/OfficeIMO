using Markdig;
using OfficeIMO.Benchmarks;
using OfficeIMO.Html;
using OfficeIMO.Markdown.Html;

namespace OfficeIMO.Markdown.Benchmarks;

internal static class HtmlToMarkdownBenchmarkValidation {
    private static readonly MarkdownPipeline SemanticPipeline = new MarkdownPipelineBuilder()
        .UsePipeTables()
        .Build();

    /// <summary>
    /// Checks the measured Markdown outputs: each keeps the corpus' expected content, and each renders (through
    /// Markdig) to the same normalized HTML as OfficeIMO's. Records the result per library when
    /// <paramref name="recordValidation"/> is set, and throws when any library differs.
    /// </summary>
    internal static void AssertDefaultEquivalent(
        string corpusName,
        string officeMarkdown,
        bool recordValidation,
        params (string Library, string Markdown)[] others) {
        const string caseName = "Default_Profile";
        string expectedFragment = HtmlToMarkdownBenchmarkCorpus.GetExpectedFragment(corpusName);
        string officeHtml = Render(officeMarkdown);
        var failures = new List<string>();
        foreach ((string library, string markdown) in others) {
            string html = Render(markdown);
            string? failure = null;
            if (!PreservesFragment(officeMarkdown, expectedFragment)) {
                failure = $"OfficeIMO default did not preserve expected benchmark content '{expectedFragment}'.";
            } else if (!PreservesFragment(markdown, expectedFragment)) {
                failure = $"{library} default did not preserve expected benchmark content '{expectedFragment}'.";
            } else if (!string.Equals(officeHtml, html, StringComparison.Ordinal)) {
                failure = $"HTML-to-Markdown output of {library} differs semantically for corpus '{corpusName}'. " +
                    MarkdownBenchmarkValidation.DescribeDifference(officeHtml, html, library) +
                    " Keep this corpus out of the competitive benchmark until every measured path produces equivalent rendered HTML.";
            }

            if (failure is not null) failures.Add(failure);
            if (!recordValidation) continue;
            string detail = $"CorpusName={corpusName}; expected fragment '{expectedFragment}'; rendered HTML characters OfficeIMO={officeHtml.Length}, {library}={html.Length}";
            if (failure is null) {
                BenchmarkOutputValidationLog.Passed("OfficeIMO", detail + "; identical rendered HTML", caseName);
                BenchmarkOutputValidationLog.Passed(library, detail + "; identical rendered HTML", caseName);
            } else {
                BenchmarkOutputValidationLog.Failed("OfficeIMO", detail + "; " + failure, caseName);
                BenchmarkOutputValidationLog.Failed(library, detail + "; " + failure, caseName);
            }
        }

        if (failures.Count > 0) throw new InvalidOperationException(string.Join(Environment.NewLine, failures));
    }

    private static string Render(string markdown) =>
        MarkdownBenchmarkValidation.NormalizeHtml(Markdig.Markdown.ToHtml(markdown, SemanticPipeline));

    private static bool PreservesFragment(string markdown, string expectedFragment) =>
        !string.IsNullOrWhiteSpace(markdown) && markdown.Contains(expectedFragment, StringComparison.Ordinal);

    internal static void AssertAllDefaultComparisons() {
        var officeOptions = HtmlMarkdownExportOptions.CreateOfficeIMOProfile();
        var reverseConverter = new ReverseMarkdown.Converter();
        foreach (string corpusName in HtmlToMarkdownBenchmarkCorpus.ComparisonNames) {
            string html = HtmlToMarkdownBenchmarkCorpus.Get(corpusName);
            string officeMarkdown = HtmlConversionDocument.Parse(html).ToMarkdown(officeOptions).ToMarkdown();
            string reverseMarkdown = reverseConverter.Convert(html);
            AssertDefaultEquivalent(
                corpusName,
                officeMarkdown,
                recordValidation: false,
#if NET10_0_OR_GREATER
                ("Meziantou.Framework.HtmlToMarkdown", Meziantou.Framework.HtmlToMarkdown.Convert(html)),
#endif
                ("ReverseMarkdown", reverseMarkdown));
        }
    }
}
