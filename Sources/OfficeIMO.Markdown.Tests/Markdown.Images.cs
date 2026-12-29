using Color = OfficeIMO.OfficeColor;
using OfficeIMO.Word;
using OfficeIMO.Word.Markdown;
using OfficeIMO.Markdown.Pdf;
using OfficeIMO.Markdown.Html;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Markdown {
        [Fact]
        public void MarkdownReader_PreservesWindowsImagePathsUnlessFileUrlsAreDisallowed() {
            const string windowsPath = @"C:\Reports\Images\OfficeIMO.png";
            string markdown = $"![Local]({windowsPath})";

            var document = global::OfficeIMO.Markdown.MarkdownDocument.Parse(markdown);
            var image = Assert.IsType<global::OfficeIMO.Markdown.ImageBlock>(Assert.Single(document.Blocks));

            Assert.Equal(windowsPath, image.Path);

            var blocked = global::OfficeIMO.Markdown.MarkdownDocument.Parse(markdown, new global::OfficeIMO.Markdown.MarkdownLoadOptions {
                DisallowFileUrls = true
            });

            Assert.DoesNotContain(blocked.Blocks, block => block is global::OfficeIMO.Markdown.ImageBlock);
        }

        [Fact]
        public void MarkdownToWord_ParsesImageHints() {
            string imagePath = Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "..", "..", "Assets", "OfficeIMO.png"));
            const string remoteUrl = "https://images.example.test/logo.png";
            string md = $"![Local]({imagePath}){{width=40 height=30}}\n" +
                        $"![Remote]({remoteUrl}){{width=50 height=20}}";
            using var doc = OfficeIMO.Markdown.MarkdownDocument.Parse(md).ToWord(new MarkdownWordExportOptions {
                ImageSources = { IncludeRemoteImages = true, IncludeLocalFiles = true, Resolver = uri => uri.AbsoluteUri == remoteUrl ? File.ReadAllBytes(imagePath) : null }
            }, out OfficeConversionReport report);
            string[] warnings = report.Diagnostics.Select(diagnostic => diagnostic.Message).ToArray();

            Assert.Equal(2, doc.Images.Count);
            Assert.Empty(warnings);

            string dataUri = "data:image/png;base64," + Convert.ToBase64String(File.ReadAllBytes(imagePath));
            var sizedDocuments = new[] {
                OfficeIMO.Markdown.MarkdownDocument.Parse($"![Badge]({dataUri}){{width=96 height=48}}"),
                OfficeIMO.Markdown.MarkdownDocument.Parse($"![Badge]({dataUri}){{width=96px height=48px}}"),
                OfficeIMO.Markdown.MarkdownDocument.Parse($"![Badge]({dataUri}){{width=1in height=36pt}}"),
                CreateImageDocument(dataUri),
                OfficeIMO.Html.HtmlConversionDocument.Parse($"<figure><img src=\"{dataUri}\" width=\"96\" height=\"48\" /></figure>").ToMarkdown(),
                OfficeIMO.Html.HtmlConversionDocument.Parse($"<figure><img src=\"{dataUri}\" style=\"width:1in;height:36pt\" /></figure>").ToMarkdown()
            };
            foreach (var sized in sizedDocuments) {
                using (sized) {
                    var image = Assert.IsType<OfficeIMO.Markdown.ImageBlock>(Assert.Single(sized.Blocks));
                    Assert.Equal(OfficeIMO.OfficeLength.Inches(1), image.Width);
                    Assert.Equal(OfficeIMO.OfficeLength.Inches(0.5), image.Height);
                    Assert.Contains("{width=96 height=48}", sized.ToMarkdown(), StringComparison.Ordinal);
                    string html = sized.ToHtml(new OfficeIMO.Markdown.MarkdownHtmlExportOptions());
                    Assert.Contains("width=\"96\"", html, StringComparison.Ordinal);
                    Assert.Contains("height=\"48\"", html, StringComparison.Ordinal);
                    var native = OfficeIMO.Markdown.MarkdownNativeDocument.Parse(sized.ToMarkdown());
                    var nativeImage = Assert.IsType<OfficeIMO.Markdown.MarkdownNativeImageBlock>(Assert.Single(native.Blocks));
                    Assert.Equal(OfficeIMO.OfficeLength.Inches(1), nativeImage.Width);
                    Assert.Equal(OfficeIMO.OfficeLength.Inches(0.5), nativeImage.Height);
                    Assert.Contains("{width=96 height=48}", Assert.Single(native.ToSnapshot().Blocks).Markdown!, StringComparison.Ordinal);

                    using var word = sized.ToWord();
                    using var wordBytes = new MemoryStream(word.ToBytes());
                    using var reopenedWord = WordDocument.Load(wordBytes);
                    var wordImage = Assert.Single(reopenedWord.Images);
                    Assert.Equal(72d, wordImage.Width!.Value.ToPoints(), 4);
                    Assert.Equal(36d, wordImage.Height!.Value.ToPoints(), 4);

                    using var pdf = sized.ToPdf();
                    using var pdfBytes = new MemoryStream(pdf.ToBytes());
                    using var reopenedPdf = OfficeIMO.Pdf.PdfDocument.Load(pdfBytes);
                    var placement = Assert.Single(reopenedPdf.Images.GetPlacements());
                    Assert.Equal(72d, placement.Width, 4);
                    Assert.Equal(36d, placement.Height, 4);
                }
            }
            using var fractional = OfficeIMO.Markdown.MarkdownDocument.Create();
            fractional.AddImage(dataUri, "Fractional", width: OfficeIMO.OfficeLength.Emus(919163), height: OfficeIMO.OfficeLength.Emus(459581));
            foreach (var rawHtmlHandling in new[] {
                OfficeIMO.Markdown.MarkdownRawHtmlHandling.Allow,
                OfficeIMO.Markdown.MarkdownRawHtmlHandling.Strip
            }) {
                string fractionalHtml = fractional.ToHtml(new OfficeIMO.Markdown.MarkdownHtmlExportOptions {
                    RawHtmlHandling = rawHtmlHandling
                });
                Assert.Contains("style=\"", fractionalHtml, StringComparison.Ordinal);
                using var imported = OfficeIMO.Html.HtmlConversionDocument.Parse("<figure>" + fractionalHtml + "</figure>").ToMarkdown();
                var importedImage = Assert.IsType<OfficeIMO.Markdown.ImageBlock>(Assert.Single(imported.Blocks));
                Assert.Equal(OfficeIMO.OfficeLength.Emus(919163), importedImage.Width);
                Assert.Equal(OfficeIMO.OfficeLength.Emus(459581), importedImage.Height);
            }
        }

        [Fact]
        public void MarkdownToWord_Result_Reports_Unresolved_Remote_Images() {
            global::OfficeIMO.Markdown.MarkdownDocument markdown = global::OfficeIMO.Markdown.MarkdownDocument.Parse(
                "![Remote](https://images.example.test/logo.png)");

            using WordDocument document = markdown.ToWord(null, out OfficeConversionReport report);

            Assert.True(report.HasLoss);
            Assert.Single(document.Hyperlinks);
            Assert.Contains(report.Diagnostics, diagnostic =>
                diagnostic.Code == "markdown-to-word-warning" &&
                diagnostic.Message.Contains("IncludeRemoteImages", StringComparison.Ordinal));
            Assert.Throws<OfficeConversionException>(() => markdown.ToWord(new MarkdownWordExportOptions { LossPolicy = OfficeLossPolicy.Fail }));
        }

        [Fact]
        public void MarkdownToWord_UsesNaturalSizeWhenNoHints() {
            string imagePath = Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "..", "..", "Assets", "OfficeIMO.png"));
            string md = $"![Local]({imagePath})";
            var doc = OfficeIMO.Markdown.MarkdownDocument.Parse(md).ToWord(new MarkdownWordExportOptions {
                ImageSources = { IncludeLocalFiles = true }
            });

            var image = OfficeIMO.OfficeImageReader.Identify(imagePath);

            Assert.Single(doc.Images);
            Assert.Equal("Local", doc.Images[0].AltText);
            Assert.Equal(image.Width, (doc.Images[0].Width?.ToPixels()));
            Assert.Equal(image.Height, (doc.Images[0].Height?.ToPixels()));

        }

        [Fact]
        public void MarkdownToWord_RestoresDataUriImagesExportedByWordToMarkdown() {
            string imagePath = Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "..", "..", "Assets", "OfficeIMO.png"));
            using var source = WordDocument.Create();
            source.AddParagraph("Before ");
            source.AddParagraph().AddImage(imagePath,options:new OfficeIMO.Word.WordImageOptions { AltText = "Logo" });
            source.AddParagraph("After");

            string markdown = ((source.ToMarkdown(new WordMarkdownExportOptions()).ToMarkdown()));
            using var restored = OfficeIMO.Markdown.MarkdownDocument.Parse(markdown).ToWord();

            Assert.Contains("data:image/png;base64", markdown, StringComparison.Ordinal);
            Assert.Single(restored.Images);
            Assert.Equal("Logo", restored.Images[0].AltText);
        }

        [Fact]
        public void MarkdownToWord_Rejects_Oversized_DataUri_Before_Decoding() {
            const string markdown = "![Too large](data:image/png;base64,AAAA)";

            using var doc = OfficeIMO.Markdown.MarkdownDocument.Parse(markdown).ToWord(new MarkdownWordExportOptions {
                ImageSources = { MaxDataUriBytes = 1 }
            }, out OfficeConversionReport report);
            string[] warnings = report.Diagnostics.Select(diagnostic => diagnostic.Message).ToArray();

            Assert.Empty(doc.Images);
            Assert.Contains(warnings, warning => warning.Contains("exceeding the configured limit", StringComparison.OrdinalIgnoreCase));
        }

        [Fact]
        public void MarkdownToWord_Invalid_DataUri_Image_Falls_Back_With_Warning() {
            const string markdown = "![Bad image](data:image/png;base64,AAAA)";

            using var doc = OfficeIMO.Markdown.MarkdownDocument.Parse(markdown).ToWord(null, out OfficeConversionReport report);
            string[] warnings = report.Diagnostics.Select(diagnostic => diagnostic.Message).ToArray();

            Assert.Empty(doc.Images);
            Assert.Contains(doc.Paragraphs, paragraph => paragraph.Text.Contains("Bad image", StringComparison.Ordinal));
            Assert.Contains(warnings, warning => warning.Contains("could not be inserted", StringComparison.OrdinalIgnoreCase));
        }

        [Fact]
        public void MarkdownToWord_RendersInlineLocalImagesInsideParagraphs() {
            string imagePath = Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "..", "..", "Assets", "OfficeIMO.png"));
            string md = $"Before ![Logo]({imagePath}) after";

            using var doc = OfficeIMO.Markdown.MarkdownDocument.Parse(md).ToWord(new MarkdownWordExportOptions {
                ImageSources = { IncludeLocalFiles = true }
            });

            string roundTrip = ((doc.ToMarkdown(new WordMarkdownExportOptions()).ToMarkdown()));

            Assert.Single(doc.Images);
            Assert.Contains("Before", roundTrip, StringComparison.Ordinal);
            Assert.Contains("![Logo](data:image/png;base64", roundTrip, StringComparison.Ordinal);
            Assert.Contains("after", roundTrip, StringComparison.Ordinal);
        }

        [Theory]
        [InlineData("![One](IMG)[link](https://example.com) and ![Two](IMG)[next](https://example.org)")]
        [InlineData("Start ![One](IMG)[link](https://example.com) and ![Two](IMG)[next](https://example.org)")]
        [InlineData("- ![One](IMG)[link](https://example.com) and ![Two](IMG)[next](https://example.org)")]
        public void InlineImagesStayBetweenTheLinksAndTextAroundThem(string source) {
            string imagePath = Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "..", "..", "Assets", "OfficeIMO.png"));
            source = source.Replace("IMG", "data:image/png;base64," + Convert.ToBase64String(File.ReadAllBytes(imagePath)));
            using var doc = OfficeIMO.Markdown.MarkdownDocument.Parse(source).ToWord();
            using var saved = new MemoryStream(doc.ToBytes());
            using var archive = new System.IO.Compression.ZipArchive(saved);
            using var part = archive.GetEntry("word/document.xml")!.Open();
            var content = System.Xml.Linq.XDocument.Load(part).Descendants()
                .Where(node => node.Name.LocalName is "t" or "docPr")
                .Select(node => node.Name.LocalName == "t" ? node.Value : "[" + (string?)node.Attribute("descr") + "]");

            Assert.EndsWith("[One]link and [Two]next", string.Concat(content), StringComparison.Ordinal);
        }

        [Theory]
        [InlineData("![One](one.png) text")]
        [InlineData("![One](one.png){width=10} text")]
        [InlineData("![One](one.png){note} text")]
        [InlineData("[![One](one.png)](https://example.com) text")]
        public void TextBehindALeadingImageIsKept(string source) {
            string text = OfficeIMO.Markdown.MarkdownDocument.Parse(source).ToHtml();

            Assert.Contains("<img", text, StringComparison.Ordinal);
            Assert.EndsWith("text", System.Text.RegularExpressions.Regex.Replace(text, "<[^>]*>", string.Empty).Trim(), StringComparison.Ordinal);
        }

        [Fact]
        public void MarkdownToWord_FitsImageToPageContentWidthWhenEnabled() {
            string imagePath = Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "..", "..", "Assets", "OfficeIMO.png"));
            string md = $"![Local]({imagePath}){{width=1200 height=300}}";
            var doc = OfficeIMO.Markdown.MarkdownDocument.Parse(md).ToWord(new MarkdownWordExportOptions {
                ImageSources = { IncludeLocalFiles = true },
                ImageLayout = { FitMode = WordMarkdownImageFitMode.PageContentWidth, AllowUpscale = true },
                DefaultPageSize = WordPaperSize.Letter
            });

            Assert.Single(doc.Images);
            Assert.InRange((doc.Images[0].Width?.ToPixels()) ?? 0, 623, 625);
            Assert.InRange((doc.Images[0].Height?.ToPixels()) ?? 0, 155, 157);
        }

        [Fact]
        public void MarkdownToWord_FitsInlineListImagesToIndentedContextWidth() {
            string imagePath = Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "..", "..", "Assets", "OfficeIMO.png"));
            string md = $"- ![Local]({imagePath}){{width=1200 height=300}}";
            var doc = OfficeIMO.Markdown.MarkdownDocument.Parse(md).ToWord(new MarkdownWordExportOptions {
                ImageSources = { IncludeLocalFiles = true },
                ImageLayout = { FitMode = WordMarkdownImageFitMode.ContextContentWidth, AllowUpscale = true },
                DefaultPageSize = WordPaperSize.Letter
            });

            Assert.Single(doc.Images);
            Assert.InRange((doc.Images[0].Width?.ToPixels()) ?? 0, 488, 490);
        }

        [Fact]
        public void MarkdownToWord_AppliesConfiguredImageMaxWidth() {
            string imagePath = Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "..", "..", "Assets", "OfficeIMO.png"));
            string md = $"![Local]({imagePath}){{width=1200 height=300}}";
            var doc = OfficeIMO.Markdown.MarkdownDocument.Parse(md).ToWord(new MarkdownWordExportOptions {
                ImageSources = { IncludeLocalFiles = true },
                ImageLayout = { MaxWidth = global::OfficeIMO.OfficeLength.Inches(5) }
            });

            Assert.Single(doc.Images);
            Assert.InRange((doc.Images[0].Width?.ToPixels()) ?? 0, 479.5, 480.5);
            Assert.InRange((doc.Images[0].Height?.ToPixels()) ?? 0, 119.5, 120.5);
        }

        [Fact]
        public void MarkdownToWord_AppliesConfiguredImageMaxWidthPercentOfContent() {
            string imagePath = Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "..", "..", "Assets", "OfficeIMO.png"));
            string md = $"![Local]({imagePath}){{width=1200 height=300}}";
            var doc = OfficeIMO.Markdown.MarkdownDocument.Parse(md).ToWord(new MarkdownWordExportOptions {
                ImageSources = { IncludeLocalFiles = true },
                DefaultPageSize = WordPaperSize.Letter,
                ImageLayout = { MaxWidthPercentOfContent = 50, AllowUpscale = true }
            });

            Assert.Single(doc.Images);
            Assert.InRange((doc.Images[0].Width?.ToPixels()) ?? 0, 311, 313);
            Assert.InRange((doc.Images[0].Height?.ToPixels()) ?? 0, 77, 79);
        }

        [Fact]
        public void MarkdownToWord_AppliesConfiguredImageMaxHeight() {
            string imagePath = Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "..", "..", "Assets", "OfficeIMO.png"));
            string md = $"![Local]({imagePath}){{width=1200 height=300}}";
            var doc = OfficeIMO.Markdown.MarkdownDocument.Parse(md).ToWord(new MarkdownWordExportOptions {
                ImageSources = { IncludeLocalFiles = true },
                ImageLayout = { MaxHeight = global::OfficeIMO.OfficeLength.Points(75) }
            });

            Assert.Single(doc.Images);
            Assert.InRange((doc.Images[0].Height?.ToPixels()) ?? 0, 99.5, 100.5);
            Assert.InRange((doc.Images[0].Width?.ToPixels()) ?? 0, 399.5, 400.5);
        }

        [Fact]
        public void MarkdownToWord_EmitsImageLayoutDiagnosticsWhenScaled() {
            string imagePath = Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "..", "..", "Assets", "OfficeIMO.png"));
            string md = $"![Local]({imagePath}){{width=1200 height=300}}";
            var diagnostics = new List<WordMarkdownImageLayoutDiagnostic>();

            using var doc = OfficeIMO.Markdown.MarkdownDocument.Parse(md).ToWord(new MarkdownWordExportOptions {
                ImageSources = { IncludeLocalFiles = true },
                ImageLayout = { MaxWidth = global::OfficeIMO.OfficeLength.Inches(5) },
                OnImageLayoutDiagnostic = diagnostics.Add
            });

            Assert.Single(doc.Images);
            var diagnostic = Assert.Single(diagnostics);
            Assert.True(diagnostic.ScaledByLayout);
            Assert.Equal("block-local", diagnostic.Context);
            Assert.Equal(1200, diagnostic.RequestedWidth?.ToPixels());
            Assert.InRange(diagnostic.FinalWidth?.ToPixels() ?? 0, 479.5, 480.5);

            Assert.Equal(imagePath, diagnostic.Source);
            Assert.Equal(300, diagnostic.RequestedHeight?.ToPixels());
            Assert.Equal(489, diagnostic.NaturalWidth?.ToPixels());
            Assert.Equal(436, diagnostic.NaturalHeight?.ToPixels());
            Assert.Equal(480, diagnostic.EffectiveMaxWidth?.ToPixels());
            Assert.Equal(436, diagnostic.EffectiveMaxHeight?.ToPixels());
            Assert.Equal(120, diagnostic.FinalHeight?.ToPixels());

            using var savedBytes = new MemoryStream(doc.ToBytes());
            using var reopened = WordDocument.Load(savedBytes);
            var savedImage = Assert.Single(reopened.Images);
            Assert.Equal(360D, savedImage.Width!.Value.ToPoints(), 4);
            Assert.Equal(90D, savedImage.Height!.Value.ToPoints(), 4);
        }

        [Fact]
        public void WordToMarkdown_WritesImageDescription() {
            using var doc = WordDocument.Create();
            string imagePath = Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "..", "..", "Assets", "OfficeIMO.png"));
            doc.AddParagraph().AddImage(imagePath);
            doc.Images[0].AltText = "Sample";

            string markdown = ((doc.ToMarkdown(new WordMarkdownExportOptions()).ToMarkdown()));

            Assert.Contains("![Sample]", markdown);
        }

        private static OfficeIMO.Markdown.MarkdownDocument CreateImageDocument(string dataUri) {
            var document = OfficeIMO.Markdown.MarkdownDocument.Create();
            document.AddImage(dataUri, "Badge", width: OfficeIMO.OfficeLength.Inches(1), height: OfficeIMO.OfficeLength.Inches(0.5));
            return document;
        }
    }
}
