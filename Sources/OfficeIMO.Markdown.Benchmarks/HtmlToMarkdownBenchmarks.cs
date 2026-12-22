using BenchmarkDotNet.Attributes;
using OfficeIMO.Html;
using OfficeIMO.Markdown.Html;

namespace OfficeIMO.Markdown.Benchmarks;

[MemoryDiagnoser]
public class HtmlToMarkdownBenchmarks {
    private HtmlMarkdownExportOptions _officeOptions = null!;
    private ReverseMarkdown.Converter _reverseDefault = null!;
    private string _html = string.Empty;

    [ParamsSource(nameof(CorpusNames))]
    public string CorpusName { get; set; } = string.Empty;

    public IEnumerable<string> CorpusNames() => HtmlToMarkdownBenchmarkCorpus.ComparisonNames;

    [GlobalSetup]
    public void Setup() {
        _officeOptions = HtmlMarkdownExportOptions.CreateOfficeIMOProfile();
        _reverseDefault = new ReverseMarkdown.Converter();
        _html = HtmlToMarkdownBenchmarkCorpus.Get(CorpusName);
        HtmlToMarkdownBenchmarkValidation.AssertDefaultEquivalent(
            CorpusName,
            OfficeIMO_Default_Profile(),
            recordValidation: true,
#if NET10_0_OR_GREATER
            ("Meziantou.Framework.HtmlToMarkdown", Meziantou_Default_Profile()),
#endif
            ("ReverseMarkdown", ReverseMarkdown_Default_Profile()));
    }

    [Benchmark(Baseline = true, Description = "OfficeIMO")]
    [BenchmarkCategory("library:OfficeIMO", "case:Default_Profile")]
    public string OfficeIMO_Default_Profile() => HtmlConversionDocument.Parse(_html).ToMarkdown(_officeOptions).ToMarkdown();

    [Benchmark(Description = "ReverseMarkdown")]
    [BenchmarkCategory("library:ReverseMarkdown", "case:Default_Profile")]
    public string ReverseMarkdown_Default_Profile() => _reverseDefault.Convert(_html);

#if NET10_0_OR_GREATER
    [Benchmark(Description = "Meziantou")]
    [BenchmarkCategory("library:Meziantou.Framework.HtmlToMarkdown", "case:Default_Profile")]
    public string Meziantou_Default_Profile() => Meziantou.Framework.HtmlToMarkdown.Convert(_html);
#endif
}

[MemoryDiagnoser]
public class HtmlToMarkdownOfficeProfileBenchmarks {
    private HtmlConversionDocument _document = null!;
    private HtmlMarkdownExportOptions _officeOptions = null!;
    private HtmlMarkdownExportOptions _githubOptions = null!;
    private HtmlMarkdownExportOptions _commonMarkOptions = null!;

    [ParamsSource(nameof(CorpusNames))]
    public string CorpusName { get; set; } = string.Empty;

    public IEnumerable<string> CorpusNames() => HtmlToMarkdownBenchmarkCorpus.Names;

    [GlobalSetup]
    public void Setup() {
        _officeOptions = HtmlMarkdownExportOptions.CreateOfficeIMOProfile();
        _githubOptions = HtmlMarkdownExportOptions.CreateGitHubFlavoredMarkdownProfile();
        _commonMarkOptions = HtmlMarkdownExportOptions.CreateCommonMarkProfile();
        _document = HtmlConversionDocument.Parse(HtmlToMarkdownBenchmarkCorpus.Get(CorpusName));
        ValidateConverterOutputs(HtmlToMarkdownBenchmarkCorpus.GetExpectedFragment(CorpusName));
    }

    [Benchmark]
    public string OfficeIMO_GitHub_Profile() => _document.ToMarkdown(_githubOptions).ToMarkdown();

    [Benchmark]
    public string OfficeIMO_CommonMark_Profile() => _document.ToMarkdown(_commonMarkOptions).ToMarkdown();

    [Benchmark]
    public string OfficeIMO_Default_Profile() => _document.ToMarkdown(_officeOptions).ToMarkdown();

    private void ValidateConverterOutputs(string expectedFragment) {
        ValidateOutput(nameof(OfficeIMO_GitHub_Profile), OfficeIMO_GitHub_Profile(), expectedFragment);
        ValidateOutput(nameof(OfficeIMO_CommonMark_Profile), OfficeIMO_CommonMark_Profile(), expectedFragment);
        ValidateOutput(nameof(OfficeIMO_Default_Profile), OfficeIMO_Default_Profile(), expectedFragment);
    }

    private static void ValidateOutput(string laneName, string markdown, string expectedFragment) {
        if (string.IsNullOrWhiteSpace(markdown) ||
            !markdown.Contains(expectedFragment, StringComparison.Ordinal)) {
            throw new InvalidOperationException(
                $"{laneName} did not preserve expected benchmark content '{expectedFragment}'.");
        }
    }
}

[MemoryDiagnoser]
public class HtmlToMarkdownLargeArticleStageBenchmarks {
    private string _html = string.Empty;
    private HtmlConversionDocument _document = null!;
    private MarkdownDocument _markdownDocument = null!;
    private HtmlMarkdownExportOptions _options = null!;

    [GlobalSetup]
    public void Setup() {
        _html = HtmlToMarkdownBenchmarkCorpus.Get("LargeArticle");
        _options = HtmlMarkdownExportOptions.CreateOfficeIMOProfile();
        _document = HtmlConversionDocument.Parse(_html);
        _markdownDocument = _document.ToMarkdown(_options);
    }

    [Benchmark]
    public HtmlConversionDocument ParseHtml() => HtmlConversionDocument.Parse(_html);

    [Benchmark]
    public MarkdownDocument ConvertModel() => _document.ToMarkdown(_options);

    [Benchmark]
    public string RenderModel() => _markdownDocument.ToMarkdown(_options.Output);

    [Benchmark]
    public string FullConversion() => HtmlConversionDocument.Parse(_html).ToMarkdown(_options).ToMarkdown(_options.Output);
}
