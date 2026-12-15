using System.Reflection;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Word {
        // A string passed to AddHyperlink must never become a bookmark anchor: other formats
        // read a string link target as a URL, so Word takes a Uri there and names the
        // bookmark form AddBookmarkLink.
        [Fact]
        public void AddHyperlink_NeverTakesStringTarget() {
            Type[] owners = {
                typeof(WordDocument), typeof(WordSection), typeof(WordHeaderFooter),
                typeof(WordParagraph), typeof(WordRange), typeof(WordHyperlink)
            };
            var offenders = owners
                .SelectMany(type => type.GetMethods(BindingFlags.Public | BindingFlags.Instance | BindingFlags.Static | BindingFlags.DeclaredOnly))
                .Where(method => method.Name == "AddHyperlink")
                .Where(method => !method.GetParameters().Any(parameter => parameter.ParameterType == typeof(Uri)))
                .Select(method => method.DeclaringType!.Name + "." + method)
                .ToList();

            Assert.Empty(offenders);
        }

        [Fact]
        public void AddHyperlink_WritesExternalTargetAndAddBookmarkLinkWritesAnchor() {
            using var document = WordDocument.Create();
            document.AddParagraph("Target").AddBookmark("Details");

            WordHyperlink external = document.AddParagraph().AddHyperlink("Site", new Uri("https://example.com/docs"),
                new WordHyperlinkOptions { ApplyStyle = true, Tooltip = "Open the site" });
            WordHyperlink internalLink = document.AddParagraph().AddBookmarkLink("Details", "Details");

            Assert.Equal(new Uri("https://example.com/docs"), external.Uri);
            Assert.True(string.IsNullOrEmpty(external.Anchor));
            Assert.Equal("Open the site", external.Tooltip);
            Assert.Equal("Details", internalLink.Anchor);
            Assert.Null(internalLink.Uri);
        }
    }
}
