using OfficeIMO.Word.Html;
using OfficeIMO.Word.Markdown;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word;
using System.Net.Http;
using Xunit;

namespace OfficeIMO.Shared.Tests;

public class ConversionOptionsTests {
    [Fact]
    public void HtmlToWordOptions_ExposeFontFamily() {
        var options = new HtmlWordExportOptions {
            FontFamily = "Calibri",
            MaxImageBytes = 1024,
            MaxTotalImageBytes = 4096,
            Limits = { MaxHtmlNodes = 1000, MaxHtmlDepth = 64, MaxCssBytes = 8192, MaxTotalCssBytes = 16384 },
            MaxTableCells = 10000,
            IncludeAccessibilityDiagnostics = true
        };
        Assert.Equal("Calibri", options.FontFamily);
        Assert.Equal(1024, options.MaxImageBytes);
        Assert.Equal(4096, options.MaxTotalImageBytes);
        Assert.Equal(1000, options.Limits.MaxHtmlNodes);
        Assert.Equal(64, options.Limits.MaxHtmlDepth);
        Assert.Equal(8192, options.Limits.MaxCssBytes);
        Assert.Equal(16384, options.Limits.MaxTotalCssBytes);
        Assert.Equal(10000, options.MaxTableCells);
        Assert.Equal(WordHtmlImageProcessingMode.EmbedDataUriOnly, options.ImageProcessing);
        Assert.Equal(32, options.MaxImageSourceCandidates);
        Assert.False(options.IncludeDocumentStylesheetLinks);
        Assert.True(options.ValidateImageContentTypes);
        Assert.Contains("image/png", options.AllowedImageContentTypes);
        Assert.Contains("https", options.AllowedImageUriSchemes);
        Assert.DoesNotContain("file", options.AllowedImageUriSchemes);
        Assert.Empty(options.AllowedImageHosts);
        Assert.True(options.ValidateStylesheetContentTypes);
        Assert.Contains("text/css", options.AllowedStylesheetContentTypes);
        Assert.Contains("https", options.AllowedStylesheetUriSchemes);
        Assert.Contains("file", options.AllowedStylesheetUriSchemes);
        Assert.Empty(options.AllowedStylesheetHosts);
        Assert.Equal(10000, options.MaxTableCells);
        Assert.True(options.IncludeAccessibilityDiagnostics);
    }

    [Fact]
    public void HtmlToWordOptions_DefaultsBoundTableExpansion() {
        var options = new HtmlWordExportOptions();

        Assert.Equal(50000, options.MaxTableCells);
        Assert.Equal(WordHtmlImageProcessingMode.EmbedDataUriOnly, options.ImageProcessing);
    }

    [Fact]
    public void HtmlToWordOptions_CreateProfilesExposeExpectedPolicies() {
        var defaultProfile = HtmlWordExportOptions.CreateOfficeIMOProfile();
        Assert.False(defaultProfile.IncludeDocumentStylesheetLinks);
        Assert.Equal(WordHtmlImageProcessingMode.Embed, defaultProfile.ImageProcessing);
        Assert.Contains("https", defaultProfile.AllowedImageUriSchemes);
        Assert.Contains("file", defaultProfile.AllowedImageUriSchemes);
        Assert.Contains("https", defaultProfile.AllowedStylesheetUriSchemes);
        Assert.True(defaultProfile.HyperlinkUrlPolicy.DisallowScriptUrls);
        Assert.True(defaultProfile.HyperlinkUrlPolicy.DisallowFileUrls);
        Assert.False(defaultProfile.HyperlinkUrlPolicy.AllowDataUrls);
        Assert.Null(defaultProfile.Limits.MaxHtmlNodes);
        Assert.Null(defaultProfile.MaxTableCells);

        var untrustedProfile = HtmlWordExportOptions.UntrustedDefaults;
        Assert.False(untrustedProfile.IncludeDocumentStylesheetLinks);
        Assert.Equal(WordHtmlImageProcessingMode.EmbedDataUriOnly, untrustedProfile.ImageProcessing);
        Assert.Equal(TimeSpan.FromSeconds(5), untrustedProfile.ResourceTimeout);
        Assert.Equal(10000, untrustedProfile.Limits.MaxHtmlNodes);
        Assert.Equal(64, untrustedProfile.Limits.MaxHtmlDepth);
        Assert.Equal(256L * 1024L, untrustedProfile.Limits.MaxCssBytes);
        Assert.Equal(512L * 1024L, untrustedProfile.Limits.MaxTotalCssBytes);
        Assert.Equal(50000, untrustedProfile.MaxTableCells);
        Assert.Equal(new[] { "data" }, untrustedProfile.AllowedImageUriSchemes);
        Assert.Empty(untrustedProfile.AllowedStylesheetUriSchemes);
        Assert.True(untrustedProfile.IncludeAccessibilityDiagnostics);

        var trustedProfile = HtmlWordExportOptions.CreateTrustedDocumentProfile();
        Assert.True(trustedProfile.IncludeDocumentStylesheetLinks);
        Assert.Equal(WordHtmlImageProcessingMode.Embed, trustedProfile.ImageProcessing);
        Assert.Contains("file", trustedProfile.AllowedImageUriSchemes);
        Assert.True(trustedProfile.ValidateImageContentTypes);
        Assert.True(trustedProfile.ValidateStylesheetContentTypes);
    }

    [Fact]
    public void HtmlToWordOptions_CloneCopiesConfigurationWithoutDiagnostics() {
        using var httpClient = new HttpClient();
        Action<WordHtmlStyleMissingEventArgs> handler = _ => { };
        var options = HtmlWordExportOptions.CreateTrustedDocumentProfile();
        options.FontFamily = "Aptos";
        options.QuotePrefix = "[";
        options.QuoteSuffix = "]";
        options.DefaultPageSize = WordPageSize.A4;
        options.DefaultOrientation = OfficePageOrientation.Landscape;
        options.IncludeListStyles = true;
        options.ContinueNumbering = true;
        options.SupportsHeadingNumbering = true;
        options.BasePath = "C:\\Temp";
        options.NoteReferenceType = WordHtmlNoteReferenceType.Endnote;
        options.LinkNoteUrls = false;
        options.HyperlinkUrlPolicy.DisallowFileUrls = false;
        options.HyperlinkUrlPolicy.RestrictUrlSchemes = true;
        options.HyperlinkUrlPolicy.AllowedUrlSchemes.Clear();
        options.HyperlinkUrlPolicy.AllowedUrlSchemes.Add("https");
        options.ImageProcessing = WordHtmlImageProcessingMode.LinkExternal;
        options.HttpClient = httpClient;
        options.ResourceTimeout = TimeSpan.FromSeconds(7);
        options.MaxImageBytes = 11;
        options.MaxTotalImageBytes = 22;
        options.MaxRemoteImageCandidateProbes = null;
        options.MaxImageSourceCandidates = 12;
        options.ValidateImageContentTypes = false;
        options.ValidateStylesheetContentTypes = false;
        options.Limits.MaxHtmlNodes = 33;
        options.Limits.MaxHtmlDepth = 44;
        options.Limits.MaxCssBytes = 55;
        options.Limits.MaxTotalCssBytes = 66;
        options.MaxTableCells = 77;
        options.StyleMissingHandler = handler;
        options.IncludeAccessibilityDiagnostics = true;
        options.ImportHtmlComments = true;
        options.HtmlCommentAuthor = "HTML Reviewer";
        options.HtmlCommentInitials = "HR";
        options.UnsupportedCssHandling = WordHtmlUnsupportedCssHandling.Error;
        options.PreformattedTextAsTable = true;
        options.TableCaptionPosition = WordHtmlTableCaptionPosition.Below;
        options.SectionTagHandling = WordHtmlSectionTagHandling.Block;
        options.ClassStyles["lead"] = WordParagraphStyles.Heading2;
        options.StylesheetPaths.Add("site.css");
        options.StylesheetContents.Add("p{color:red}");
        options.AllowedImageContentTypes.Clear();
        options.AllowedImageContentTypes.Add("image/png");
        options.AllowedImageUriSchemes.Clear();
        options.AllowedImageUriSchemes.Add("data");
        options.AllowedImageHosts.Add("images.example.test");
        options.AllowedStylesheetUriSchemes.Clear();
        options.AllowedStylesheetUriSchemes.Add("https");
        options.AllowedStylesheetHosts.Add("styles.example.test");
        options.AllowedStylesheetContentTypes.Clear();
        options.AllowedStylesheetContentTypes.Add("text/css");
        var clone = options.Clone();

        Assert.Equal(options.FontFamily, clone.FontFamily);
        Assert.Equal(options.QuotePrefix, clone.QuotePrefix);
        Assert.Equal(options.QuoteSuffix, clone.QuoteSuffix);
        Assert.Equal(options.DefaultPageSize, clone.DefaultPageSize);
        Assert.Equal(options.DefaultOrientation, clone.DefaultOrientation);
        Assert.Equal(options.IncludeListStyles, clone.IncludeListStyles);
        Assert.Equal(options.ContinueNumbering, clone.ContinueNumbering);
        Assert.Equal(options.SupportsHeadingNumbering, clone.SupportsHeadingNumbering);
        Assert.Equal(options.BasePath, clone.BasePath);
        Assert.Equal(options.NoteReferenceType, clone.NoteReferenceType);
        Assert.Equal(options.LinkNoteUrls, clone.LinkNoteUrls);
        Assert.Equal(options.HyperlinkUrlPolicy.DisallowFileUrls, clone.HyperlinkUrlPolicy.DisallowFileUrls);
        Assert.Equal(options.HyperlinkUrlPolicy.RestrictUrlSchemes, clone.HyperlinkUrlPolicy.RestrictUrlSchemes);
        Assert.Equal(options.HyperlinkUrlPolicy.AllowedUrlSchemes, clone.HyperlinkUrlPolicy.AllowedUrlSchemes);
        Assert.Equal(options.ImageProcessing, clone.ImageProcessing);
        Assert.Same(httpClient, clone.HttpClient);
        Assert.Equal(options.ResourceTimeout, clone.ResourceTimeout);
        Assert.Equal(options.MaxImageBytes, clone.MaxImageBytes);
        Assert.Equal(options.MaxTotalImageBytes, clone.MaxTotalImageBytes);
        Assert.Equal(options.MaxRemoteImageCandidateProbes, clone.MaxRemoteImageCandidateProbes);
        Assert.Equal(options.MaxImageSourceCandidates, clone.MaxImageSourceCandidates);
        Assert.Equal(options.ValidateImageContentTypes, clone.ValidateImageContentTypes);
        Assert.Equal(options.ValidateStylesheetContentTypes, clone.ValidateStylesheetContentTypes);
        Assert.Equal(options.Limits.MaxHtmlNodes, clone.Limits.MaxHtmlNodes);
        Assert.Equal(options.Limits.MaxHtmlDepth, clone.Limits.MaxHtmlDepth);
        Assert.Equal(options.Limits.MaxCssBytes, clone.Limits.MaxCssBytes);
        Assert.Equal(options.Limits.MaxTotalCssBytes, clone.Limits.MaxTotalCssBytes);
        Assert.Equal(options.MaxTableCells, clone.MaxTableCells);
        Assert.Same(handler, clone.StyleMissingHandler);
        Assert.Equal(options.IncludeAccessibilityDiagnostics, clone.IncludeAccessibilityDiagnostics);
        Assert.Equal(options.ImportHtmlComments, clone.ImportHtmlComments);
        Assert.Equal(options.HtmlCommentAuthor, clone.HtmlCommentAuthor);
        Assert.Equal(options.HtmlCommentInitials, clone.HtmlCommentInitials);
        Assert.Equal(options.UnsupportedCssHandling, clone.UnsupportedCssHandling);
        Assert.Equal(options.IncludeDocumentStylesheetLinks, clone.IncludeDocumentStylesheetLinks);
        Assert.Equal(options.PreformattedTextAsTable, clone.PreformattedTextAsTable);
        Assert.Equal(options.TableCaptionPosition, clone.TableCaptionPosition);
        Assert.Equal(options.SectionTagHandling, clone.SectionTagHandling);
        Assert.Equal(options.ClassStyles, clone.ClassStyles);
        Assert.Equal(options.StylesheetPaths, clone.StylesheetPaths);
        Assert.Equal(options.StylesheetContents, clone.StylesheetContents);
        Assert.Equal(options.AllowedImageContentTypes, clone.AllowedImageContentTypes);
        Assert.Equal(options.AllowedImageUriSchemes, clone.AllowedImageUriSchemes);
        Assert.Equal(options.AllowedImageHosts, clone.AllowedImageHosts);
        Assert.Equal(options.AllowedStylesheetUriSchemes, clone.AllowedStylesheetUriSchemes);
        Assert.Equal(options.AllowedStylesheetHosts, clone.AllowedStylesheetHosts);
        Assert.Equal(options.AllowedStylesheetContentTypes, clone.AllowedStylesheetContentTypes);
        clone.ClassStyles["lead"] = WordParagraphStyles.Heading3;
        clone.StylesheetPaths.Add("other.css");
        clone.HyperlinkUrlPolicy.AllowedUrlSchemes.Add("mailto");
        clone.AllowedImageUriSchemes.Add("https");

        Assert.Equal(WordParagraphStyles.Heading2, options.ClassStyles["lead"]);
        Assert.DoesNotContain("other.css", options.StylesheetPaths);
        Assert.DoesNotContain("mailto", options.HyperlinkUrlPolicy.AllowedUrlSchemes);
        Assert.DoesNotContain("https", options.AllowedImageUriSchemes);
    }

    [Fact]
    public void MarkdownToWordOptions_EnableBoundedDataUriImagesByDefault() {
        var options = new MarkdownWordExportOptions();

        Assert.True(options.ImageSources.IncludeDataUris);
        Assert.Equal(32L * 1024L * 1024L, options.ImageSources.MaxDataUriBytes);
    }

}
