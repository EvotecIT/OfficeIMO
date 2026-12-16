using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Word {
        [Fact]
        public void CoverPageTemplates_AssignPositiveSdtIds() {
            using var document = WordDocument.Create();

            document.AddCoverPage(WordCoverPageTemplate.Austin);

            var coverBlocks = FindDocPartBlocks(document, "Cover Pages");
            Assert.NotEmpty(coverBlocks);

            AssertSdtIdsArePositiveAndUnique(GetAllSdtIds(document));
        }

        [Fact]
        public void TableOfContentTemplates_AssignPositiveSdtIds() {
            using var document = WordDocument.Create();

            document.AddTableOfContents(WordTableOfContentsStyle.Template2);

            var tocBlocks = FindDocPartBlocks(document, "Table of Contents");
            Assert.NotEmpty(tocBlocks);

            AssertSdtIdsArePositiveAndUnique(GetAllSdtIds(document));
        }

        [Fact]
        public void WatermarkTemplates_AssignPositiveSdtIds() {
            using var document = WordDocument.Create();

            document.AddParagraph("Section");
            _ = document.PageSetup.Header;
            document.Sections[0].AddWatermark(new WordWatermarkOptions { Text = "Draft" });

            var watermarkBlocks = FindDocPartBlocks(document, "Watermarks");
            Assert.NotEmpty(watermarkBlocks);

            AssertSdtIdsArePositiveAndUnique(GetAllSdtIds(document));
        }

        [Fact]
        public void PageNumberTemplates_AssignPositiveSdtIds() {
            using var document = WordDocument.Create();

            document.AddParagraph("Section");
            _ = document.PageSetup.Header;
            var footer = document.Sections[0].PageSetup.GetFooter(OfficeHeaderFooterKind.Default)
                ?? throw new InvalidOperationException("Default footer was not initialized.");
            footer.AddPageNumber(new WordPageNumberOptions { Style = WordPageNumberStyle.PlainNumber });

            var pageNumberBlocks = FindDocPartBlocks(document, "Page Numbers");
            Assert.NotEmpty(pageNumberBlocks);

            AssertSdtIdsArePositiveAndUnique(GetAllSdtIds(document));
        }

        private static IReadOnlyList<SdtBlock> FindDocPartBlocks(WordDocument document, string galleryPrefix) {
            IEnumerable<SdtBlock> Enumerate(OpenXmlElement? root) {
                return root?.Descendants<SdtBlock>() ?? Enumerable.Empty<SdtBlock>();
            }

            return Enumerate(WordPartXml.Body(document))
                .Concat(WordPartXml.Headers(document).SelectMany(Enumerate))
                .Concat(WordPartXml.Footers(document).SelectMany(Enumerate))
                .Where(block => HasDocPartGallery(block, galleryPrefix))
                .ToList();
        }

        private static bool HasDocPartGallery(SdtBlock block, string galleryPrefix) {
            var gallery = block.SdtProperties?
                .GetFirstChild<SdtContentDocPartObject>()?
                .GetFirstChild<DocPartGallery>();

            return gallery?.Val?.Value != null && gallery.Val.Value.StartsWith(galleryPrefix, StringComparison.Ordinal);
        }

        private static IReadOnlyList<int> GetAllSdtIds(WordDocument document) {
            IEnumerable<SdtId> EnumerateIds(OpenXmlElement? root) {
                return root?.Descendants<SdtId>() ?? Enumerable.Empty<SdtId>();
            }

            return EnumerateIds(WordPartXml.Body(document))
                .Concat(WordPartXml.Headers(document).SelectMany(EnumerateIds))
                .Concat(WordPartXml.Footers(document).SelectMany(EnumerateIds))
                .Where(id => id.Val?.HasValue == true)
                .Select(id => id.Val!.Value)
                .ToList();
        }

        private static void AssertSdtIdsArePositiveAndUnique(IReadOnlyList<int> ids) {
            Assert.NotEmpty(ids);
            Assert.All(ids, id => Assert.InRange(id, 1, int.MaxValue - 1));
            Assert.Equal(ids.Count, ids.Distinct().Count());
        }
    }
}
