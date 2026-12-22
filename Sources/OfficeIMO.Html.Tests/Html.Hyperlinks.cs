using OfficeIMO.Word;
using OfficeIMO.Html;

using OfficeIMO.Word.Html;

using Xunit;



namespace OfficeIMO.Tests {

    public partial class Html {

        [Fact]
        public void EditingTheSchemesOfAUrlPolicyLeavesItsCopiesAndNewProfilesAlone() {
            HtmlUrlPolicy policy = HtmlUrlPolicy.CreateHyperlinkProfile();
            HtmlUrlPolicy copy = policy.Clone();
            policy.AllowedUrlSchemes.Add("ftp");
            copy.AllowedUrlSchemes.Remove("mailto");

            Assert.True(HtmlUrlPolicyEvaluator.IsAllowed("ftp://example.org/file", policy));
            Assert.True(HtmlUrlPolicyEvaluator.IsAllowed("MAILTO:a@example.org", policy));
            Assert.False(HtmlUrlPolicyEvaluator.IsAllowed("ftp://example.org/file", copy));
            Assert.False(HtmlUrlPolicyEvaluator.IsAllowed("mailto:a@example.org", copy));
            Assert.Equal(new[] { "http", "https", "mailto", "tel" }, HtmlUrlPolicy.CreateHyperlinkProfile().AllowedUrlSchemes);
        }

        [Fact]

        public void NamedHyperlinkTargetsSurviveWordConversion() {
            using var doc = HtmlConversionDocument.Parse("<p><a href=\"https://example.org\" target=\"ReportPane\">Report</a></p>").ToWord();
            Assert.Equal("ReportPane", Assert.Single(doc.ParagraphsHyperlinks).Hyperlink!.TargetFrame);
            Assert.Contains("target=\"ReportPane\"", doc.ToHtml());
        }

        [Fact]
        public void Html_Hyperlinks_Title_And_Target_External() {

            string html = "<p><a href=\"https://example.com\" title=\"Example\" target=\"_self\">Example</a></p>";



            var doc = OfficeIMO.Html.HtmlConversionDocument.Parse(html).ToWord(new HtmlWordExportOptions());



            var hyperlink = doc.ParagraphsHyperlinks[0].Hyperlink;


            Assert.NotNull(hyperlink);

            Assert.Equal("Example", hyperlink.Tooltip);

            Assert.Equal("_self", hyperlink.TargetFrame);

        }



        [Fact]

        public void Html_Hyperlinks_InternalAnchor() {

            string html = "<p id=\"top\">Top</p><p><a href=\"#top\" title=\"Back\" target=\"_blank\">Back</a></p>";



            var doc = OfficeIMO.Html.HtmlConversionDocument.Parse(html).ToWord(new HtmlWordExportOptions());



            Assert.Contains(doc.Bookmarks, b => b.Name == "top");
            Assert.Contains(doc.Bookmarks, b => string.Equals(b.Name, "_top", StringComparison.OrdinalIgnoreCase));



            var hyperlink = doc.ParagraphsHyperlinks[0].Hyperlink;


            Assert.NotNull(hyperlink);

            Assert.Equal("Back", hyperlink.Tooltip);

            Assert.Equal("_blank", hyperlink.TargetFrame);

            Assert.Equal("_top", hyperlink.Anchor);

        }


        [Fact]
        public void Html_Hyperlinks_PreserveInlineFormatting() {
            string html = "<p><a href=\"https://example.com\"><strong>Go</strong> now</a></p>";

            var doc = OfficeIMO.Html.HtmlConversionDocument.Parse(html).ToWord(new HtmlWordExportOptions());

            var paragraph = doc.ParagraphsHyperlinks[0];
            var runs = paragraph.GetRuns().Where(r => !r.IsBreak).ToList();
            var text = string.Concat(runs.Select(r => r.Text));

            Assert.Equal("Go now", text);
            Assert.Contains(runs, r => r.Text == "Go" && r.Bold);
        }

        [Fact]
        public void Html_Hyperlinks_Normalizes_WwwLinks() {
            string html = "<p><a href=\"www.site.com\">Site</a></p>";

            var doc = OfficeIMO.Html.HtmlConversionDocument.Parse(html).ToWord(new HtmlWordExportOptions());
            var hyperlink = doc.ParagraphsHyperlinks[0].Hyperlink;

            Assert.NotNull(hyperlink);
            Assert.Equal(new Uri("http://www.site.com/"), hyperlink!.Uri);
        }

        [Fact]
        public void Html_Hyperlinks_Normalizes_ProtocolRelativeLinks() {
            string html = "<p><a href=\"://www.site.com\">Site</a></p>";

            var doc = OfficeIMO.Html.HtmlConversionDocument.Parse(html).ToWord(new HtmlWordExportOptions());
            var hyperlink = doc.ParagraphsHyperlinks[0].Hyperlink;

            Assert.NotNull(hyperlink);
            Assert.Equal(new Uri("http://www.site.com/"), hyperlink!.Uri);
        }

        [Fact]
        public void Html_Hyperlinks_PreservesProtocolRelativeWebLinks() {
            string html = "<p><a href=\"//example.com/path\">Site</a></p>";

            var doc = OfficeIMO.Html.HtmlConversionDocument.Parse(html).ToWord(new HtmlWordExportOptions());
            var hyperlink = doc.ParagraphsHyperlinks[0].Hyperlink;

            Assert.NotNull(hyperlink);
            Assert.Equal(new Uri("https://example.com/path"), hyperlink!.Uri);
            Assert.False(hyperlink!.Uri!.IsFile);
        }

        [Fact]
        public void Html_Hyperlinks_InvalidHref_IsPlainText() {
            string html = "<p><a href=\"javascript:alert()\">Js</a></p>";

            var doc = OfficeIMO.Html.HtmlConversionDocument.Parse(html).ToWord(new HtmlWordExportOptions());

            Assert.Empty(doc.ParagraphsHyperlinks);
            Assert.Equal("Js", doc.Paragraphs[0].Text);
        }

        [Fact]
        public void Html_Hyperlinks_UsesConfiguredSharedUrlPolicy() {
            string html = "<p><a href=\"https://example.com/good\">Good</a> <a href=\"http://example.com/plain\">Plain</a> <a href=\"file:///C:/temp/doc.txt\">File</a></p>";
            var options = new HtmlWordExportOptions();
            options.HyperlinkUrlPolicy.RestrictUrlSchemes = true;
            options.HyperlinkUrlPolicy.AllowedUrlSchemes.Clear();
            options.HyperlinkUrlPolicy.AllowedUrlSchemes.Add("https");

            var doc = OfficeIMO.Html.HtmlConversionDocument.Parse(html).ToWord(options);

            var hyperlink = Assert.Single(doc.ParagraphsHyperlinks).Hyperlink;
            Assert.NotNull(hyperlink);
            Assert.Equal(new Uri("https://example.com/good"), hyperlink!.Uri);
            string text = string.Concat(doc.Paragraphs[0].GetRuns().Where(run => !run.IsBreak).Select(run => run.Text));
            Assert.Equal("Good Plain File", text);
        }

        [Fact]
        public void Html_Hyperlinks_AppliesPolicyAfterBaseUriResolution() {
            string html = "<base href=\"file:///C:/temp/\"><p><a href=\"doc.txt\">Doc</a></p>";

            var doc = OfficeIMO.Html.HtmlConversionDocument.Parse(html).ToWord(new HtmlWordExportOptions());

            Assert.Empty(doc.ParagraphsHyperlinks);
            Assert.Equal("Doc", doc.Paragraphs[0].Text);
        }

        [Fact]
        public void Html_Hyperlinks_AppliesPolicyToAutoLinkedTextUrls() {
            string html = "<p>Keep ftp://internal.example/file and link https://example.com/good</p>";
            var options = new HtmlWordExportOptions {
                HyperlinkUrlPolicy = HtmlUrlPolicy.CreateWebOnlyProfile()
            };

            var doc = OfficeIMO.Html.HtmlConversionDocument.Parse(html).ToWord(options);

            var hyperlink = Assert.Single(doc.ParagraphsHyperlinks).Hyperlink;
            Assert.NotNull(hyperlink);
            Assert.Equal(new Uri("https://example.com/good"), hyperlink!.Uri);
            string text = string.Concat(doc.Paragraphs[0].GetRuns().Where(run => !run.IsBreak).Select(run => run.Text));
            Assert.Equal("Keep ftp://internal.example/file and link https://example.com/good", text);
        }

        [Fact]
        public void Html_Hyperlinks_TopAnchor_CreatesBookmark() {
            string html = "<p>Start</p><p><a href=\"#top\">Move</a></p>";

            var doc = OfficeIMO.Html.HtmlConversionDocument.Parse(html).ToWord(new HtmlWordExportOptions());

            Assert.Contains(doc.Bookmarks, b => string.Equals(b.Name, "_top", StringComparison.OrdinalIgnoreCase));
            var hyperlink = doc.ParagraphsHyperlinks[0].Hyperlink;
            Assert.NotNull(hyperlink);
            Assert.Equal("_top", hyperlink!.Anchor);
        }

        [Fact]
        public void Html_Hyperlinks_DataBookmarkAttribute_AddsBookmark() {
            string html = "<p data-bookmark='CustomAnchor'>Target</p><p><a href='#CustomAnchor'>Go</a></p>";

            var doc = OfficeIMO.Html.HtmlConversionDocument.Parse(html).ToWord(new HtmlWordExportOptions());

            Assert.Contains(doc.Bookmarks, b => b.Name == "CustomAnchor");
            var hyperlink = doc.ParagraphsHyperlinks[0].Hyperlink;
            Assert.NotNull(hyperlink);
            Assert.Equal("CustomAnchor", hyperlink!.Anchor);
        }

        [Fact]
        public void Html_Hyperlinks_NameAttribute_AddsBookmark() {
            string html = "<h1><a name=\"heading1\"></a>Heading</h1><p><a href=\"#heading1\">Go</a></p>";

            var doc = OfficeIMO.Html.HtmlConversionDocument.Parse(html).ToWord(new HtmlWordExportOptions());

            Assert.Contains(doc.Bookmarks, b => b.Name == "heading1");
            var hyperlink = doc.ParagraphsHyperlinks[0].Hyperlink;
            Assert.NotNull(hyperlink);
            Assert.Equal("heading1", hyperlink!.Anchor);
        }
    }

}
