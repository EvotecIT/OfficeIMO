using OfficeIMO.Word;
using OfficeIMO.Word.Html;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class HtmlWordToHtml {
        private static string ImageAssetPath => Path.Combine(RepositoryTestPaths.Find(), "Assets", "OfficeIMO.png");

        private static WordDocument CreateDocumentWithStoredImage() {
            var document = WordDocument.Create();
            var image = document.AddParagraph().AddImage(ImageAssetPath, OfficeLength.Pixels(20), OfficeLength.Pixels(20));
            image.AltText = "Logo";
            return document;
        }

        // The image's source path is the author's disk; it must never reach the reader.
        [Fact]
        public void Test_WordToHtml_ImageSources_EmbeddingOffWithoutResolverWritesNoSourceAndNoLocalPath() {
            using var document = CreateDocumentWithStoredImage();

            string html = document.ToHtml(new WordHtmlExportOptions { EmbedImagesAsBase64 = false }, out var report);

            Assert.DoesNotContain(Path.GetDirectoryName(ImageAssetPath)!, html, StringComparison.OrdinalIgnoreCase);
            var image = new AngleSharp.Html.Parser.HtmlParser().ParseDocument(html).QuerySelector("img")!;
            Assert.False(image.HasAttribute("src"));
            Assert.Equal("Logo", image.GetAttribute("alt"));
            Assert.Equal("20", image.GetAttribute("width"));
            Assert.Contains(report.Diagnostics, _ => _.Code == "image-source-omitted");
        }

        [Theory]
        [InlineData(false)]
        [InlineData(true)]
        public void Test_WordToHtml_ImageSources_ResolverMapsEachStoredImage(bool embedImages) {
            using var document = CreateDocumentWithStoredImage();
            var resolved = new List<WordImage>();
            var options = new WordHtmlExportOptions {
                EmbedImagesAsBase64 = embedImages,
                ImageSourceResolver = _ => {
                    resolved.Add(_);
                    return "images/" + _.FileName;
                }
            };

            string html = document.ToHtml(options);

            Assert.Single(resolved);
            var image = new AngleSharp.Html.Parser.HtmlParser().ParseDocument(html).QuerySelector("img")!;
            Assert.Equal("images/" + resolved[0].FileName, image.GetAttribute("src"));
        }

        [Theory]
        [InlineData("C:\\Users\\author\\Pictures\\logo.png")]
        [InlineData("file:///C:/Users/author/Pictures/logo.png")]
        [InlineData("javascript:alert(1)")]
        public void Test_WordToHtml_ImageSources_UnsafeResolverUrlIsRejected(string url) {
            using var document = CreateDocumentWithStoredImage();
            var options = new WordHtmlExportOptions { EmbedImagesAsBase64 = false, ImageSourceResolver = _ => url };

            string html = document.ToHtml(options, out var report);

            Assert.False(new AngleSharp.Html.Parser.HtmlParser().ParseDocument(html).QuerySelector("img")!.HasAttribute("src"));
            Assert.Contains(report.Diagnostics, _ => _.Code == "unsafe-image-source-dropped");
        }

        [Fact]
        public void Test_WordToHtml_ImageSources_RejectedResolverUrlFallsBackToEmbedding() {
            using var document = CreateDocumentWithStoredImage();
            var options = new WordHtmlExportOptions { ImageSourceResolver = _ => "file:///C:/Users/author/logo.png" };

            string html = document.ToHtml(options);

            Assert.StartsWith("data:image/png;base64,", new AngleSharp.Html.Parser.HtmlParser().ParseDocument(html).QuerySelector("img")!.GetAttribute("src"));
        }

        [Theory]
        [InlineData("https://example.test/logo.png", true)]
        [InlineData("file:///C:/Users/author/Pictures/logo.png", false)]
        public void Test_WordToHtml_ImageSources_LinkedImageTargetIsPolicyChecked(string target, bool kept) {
            using var source = WordDocument.Create();
            source.AddParagraph().AddImage(new Uri("https://example.test/placeholder.png"), OfficeLength.Pixels(20), OfficeLength.Pixels(20));
            // Word's "Link to File" stores the author's local path; the API itself refuses file links.
            using var document = WordPackageFixture.Edit(source, package => {
                var main = package.MainDocumentPart!;
                var link = main.ExternalRelationships.Single(_ => _.RelationshipType.EndsWith("/image", StringComparison.Ordinal));
                main.DeleteExternalRelationship(link);
                main.AddExternalRelationship(link.RelationshipType, new Uri(target), link.Id);
            });

            string html = document.ToHtml(new WordHtmlExportOptions(), out var report);

            var image = new AngleSharp.Html.Parser.HtmlParser().ParseDocument(html).QuerySelector("img")!;
            if (kept) {
                Assert.Equal(target, image.GetAttribute("src"));
            } else {
                Assert.False(image.HasAttribute("src"));
                Assert.DoesNotContain("Users/author", html);
                Assert.Contains(report.Diagnostics, _ => _.Code == "unsafe-image-source-dropped");
            }
        }
    }
}
