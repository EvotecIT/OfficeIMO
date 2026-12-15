using OfficeIMO.Drawing;
using OfficeIMO.Html;
using OfficeIMO.Rtf;
using Xunit;

namespace OfficeIMO.Tests.Rtf;

public class RtfHtmlOptionsTests {
    [Fact]
    public void HtmlToRtfOptions_Profiles_Expose_Bounded_Untrusted_Profile() {
        HtmlRtfExportOptions defaultProfile = new HtmlRtfExportOptions();
        HtmlRtfExportOptions untrustedProfile = HtmlRtfExportOptions.UntrustedDefaults;

        Assert.Null(defaultProfile.MaxHtmlNodes);
        Assert.Null(defaultProfile.MaxHtmlDepth);
        Assert.NotNull(defaultProfile.UrlPolicy);
        Assert.Equal(10000, untrustedProfile.MaxHtmlNodes);
        Assert.Equal(64, untrustedProfile.MaxHtmlDepth);
        Assert.True(untrustedProfile.IgnoreInsignificantWhitespace);
        Assert.False(untrustedProfile.PreserveUnknownTagsAsText);
    }

    [Fact]
    public void HtmlToRtfOptions_Clone_Copies_Configuration_Without_Diagnostics() {
        var options = new HtmlRtfExportOptions {
            BaseUri = new Uri("https://example.test/root/"),
            PreserveUnknownTagsAsText = true,
            IgnoreInsignificantWhitespace = false,
            UrlPolicy = HtmlUrlPolicy.CreateWebOnlyProfile(),
            MaxHtmlNodes = 33,
            MaxHtmlDepth = 44
        };

        HtmlRtfExportOptions clone = options.Clone();

        Assert.NotSame(options, clone);
        Assert.Equal(options.BaseUri, clone.BaseUri);
        Assert.Equal(options.PreserveUnknownTagsAsText, clone.PreserveUnknownTagsAsText);
        Assert.Equal(options.IgnoreInsignificantWhitespace, clone.IgnoreInsignificantWhitespace);
        Assert.NotSame(options.UrlPolicy, clone.UrlPolicy);
        Assert.True(clone.UrlPolicy.RestrictUrlSchemes);
        Assert.Equal(options.MaxHtmlNodes, clone.MaxHtmlNodes);
        Assert.Equal(options.MaxHtmlDepth, clone.MaxHtmlDepth);
    }

    [Fact]
    public void RtfToHtmlOptions_Clone_Copies_Configuration() {
        var options = new RtfHtmlExportOptions {
            ExportProfile = RtfHtmlExportProfile.PrintReview,
            Style = OfficeHtmlStyle.Report,
            DocumentOutput = { DefaultStyles = OfficeHtmlStyleDelivery.Inline, Shell = OfficeHtmlShell.Document, Title = "Clinical note", NewLine = "\n" },
            IncludeMetadata = false,
            UrlPolicy = HtmlUrlPolicy.CreateHyperlinkProfile(),
            IncludeRoundTripMetadata = true,
            ImageExportMode = OfficeImageExportMode.None,
            MaxEmbeddedImageBytes = 123,
            ImageSourceResolver = _ => "https://example.test/image.png"
        };

        RtfHtmlExportOptions clone = options.Clone();

        Assert.NotSame(options, clone);
        Assert.Equal(options.ExportProfile, clone.ExportProfile);
        Assert.Equal(options.Style, clone.Style);
        Assert.Equal(options.DocumentOutput.DefaultStyles, clone.DocumentOutput.DefaultStyles);
        Assert.Equal(options.DocumentOutput.Shell, clone.DocumentOutput.Shell);
        Assert.Equal(options.IncludeMetadata, clone.IncludeMetadata);
        Assert.Equal(options.DocumentOutput.Title, clone.DocumentOutput.Title);
        Assert.NotSame(options.UrlPolicy, clone.UrlPolicy);
        Assert.True(clone.UrlPolicy.DisallowFileUrls);
        Assert.Equal(options.IncludeRoundTripMetadata, clone.IncludeRoundTripMetadata);
        Assert.Equal(options.ImageExportMode, clone.ImageExportMode);
        Assert.Equal(options.MaxEmbeddedImageBytes, clone.MaxEmbeddedImageBytes);
        Assert.Same(options.ImageSourceResolver, clone.ImageSourceResolver);
        Assert.Equal(options.DocumentOutput.NewLine, clone.DocumentOutput.NewLine);
    }

    [Fact]
    public void RtfToHtmlOptions_PrintReviewProfile_UsesSharedPremiumDocumentShell() {
        RtfDocument document = RtfDocument.Create();
        document.AddParagraph("Premium RTF review");

        RtfHtmlExportOptions options = new RtfHtmlExportOptions { ExportProfile = RtfHtmlExportProfile.PrintReview, Style = OfficeHtmlStyle.GitHubLike };
        string html = document.ToHtml(options);

        Assert.Contains("class=\"officeimo-html officeimo-rtf-html\"", html, StringComparison.Ordinal);
        Assert.Contains("data-officeimo-profile=\"RtfPrintReview\"", html, StringComparison.Ordinal);
        Assert.Contains("--officeimo-accent:#0969DA", html, StringComparison.Ordinal);
        Assert.Contains("@media print", html, StringComparison.Ordinal);
        Assert.Contains("<p>Premium RTF review</p>", html, StringComparison.Ordinal);
    }

    [Fact]
    public void RtfPrintReviewProfile_RoundTripsStructuredHtmlThroughNativeRtf() {
        const string sourceHtml = "<h1>Review</h1><ul><li>Ready</li><li>Verified</li></ul><table><thead><tr><th>State</th><th>Count</th></tr></thead><tbody><tr><td>Open</td><td>2</td></tr></tbody></table>";
        HtmlToRtfResult import = HtmlConversionDocument.Parse(sourceHtml).ConvertToRtfWithEvidence(new HtmlRtfExportOptions());

        RtfToHtmlResult export = import.Value.ConvertToHtmlWithEvidence(new RtfHtmlExportOptions { ExportProfile = RtfHtmlExportProfile.PrintReview, Style = OfficeHtmlStyle.Report });
        string html = export.RequireValue();

        Assert.Contains("<h1", html, StringComparison.Ordinal);
        Assert.Contains("Review", html, StringComparison.Ordinal);
        Assert.Contains("</h1>", html, StringComparison.Ordinal);
        Assert.Contains("<ul>", html, StringComparison.Ordinal);
        Assert.Contains("<li>Ready</li>", html, StringComparison.Ordinal);
        Assert.Contains("<table", html, StringComparison.Ordinal);
        Assert.Contains("<th", html, StringComparison.Ordinal);
        Assert.Contains("State", html, StringComparison.Ordinal);
        Assert.Contains("--officeimo-accent:#1D4ED8", html, StringComparison.Ordinal);
        Assert.DoesNotContain(import.Report.NativeDiagnostics, diagnostic => diagnostic.Severity == OfficeDiagnosticSeverity.Error);
        Assert.DoesNotContain(export.Report.NativeDiagnostics, diagnostic => diagnostic.Severity == OfficeDiagnosticSeverity.Error);
    }

    [Fact]
    public void Html_ToRtfDocument_MaxHtmlNodes_Stops_With_Diagnostic() {
        var options = new HtmlRtfExportOptions {
            MaxHtmlNodes = 1
        };

        OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() =>
            HtmlConversionDocument.Parse("<p>One</p><p>Two</p>").ToRtf(options));

        Assert.Equal("HtmlNodeLimitExceeded", exception.Code);
        Assert.Equal("MaxHtmlNodes", exception.LimitName);
        Assert.True(exception.Actual > exception.Limit);
        Assert.Equal(1, exception.Limit);
    }

    [Fact]
    public void Html_ToRtfDocument_MaxHtmlDepth_Stops_With_Diagnostic() {
        var options = new HtmlRtfExportOptions {
            MaxHtmlDepth = 2
        };

        OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() =>
            HtmlConversionDocument.Parse("<div><section><p>Too deep</p></section></div>").ToRtf(options));

        Assert.Equal("HtmlDepthLimitExceeded", exception.Code);
        Assert.Equal("MaxHtmlDepth", exception.LimitName);
        Assert.True(exception.Actual > exception.Limit);
        Assert.Equal(2, exception.Limit);
    }

    [Fact]
    public void Options_Can_Be_Reused_Without_Leaking_Diagnostics_Between_Results() {
        var options = new RtfHtmlExportOptions();
        RtfDocument lossy = RtfDocument.Create();
        lossy.AddImage(new byte[] { 1, 2, 3 }, options: new RtfImageOptions { Format = OfficeImageFormat.Png });
        RtfDocument clean = RtfDocument.Create();
        clean.AddParagraph("Clean");

        RtfToHtmlResult first = lossy.ConvertToHtmlWithEvidence(options);
        RtfToHtmlResult second = clean.ConvertToHtmlWithEvidence(options);

        Assert.NotEmpty(first.RtfDiagnostics);
        Assert.True(first.Report.HasLoss);
        Assert.Empty(second.RtfDiagnostics);
        Assert.False(second.Report.HasLoss);
    }
}
