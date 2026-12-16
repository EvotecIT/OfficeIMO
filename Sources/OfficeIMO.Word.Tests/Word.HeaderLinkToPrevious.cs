using OfficeIMO.Drawing;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Word {
        [Fact]
        public void UnlinkingCopiesThePreviousHeaderAndLinkingRemovesTheSectionsOwn() {
            byte[] saved;
            using (var document = WordDocument.Create()) {
                document.AddParagraph("First section");
                document.Sections[0].PageSetup.Header.AddParagraph("Shared header");
                WordSection second = document.AddSection();
                second.AddParagraph("Second section");
                WordSection third = document.AddSection();
                third.AddParagraph("Third section");

                Assert.False(document.Sections[0].PageSetup.IsHeaderLinkedToPrevious(OfficeHeaderFooterKind.Default));
                Assert.True(second.PageSetup.IsHeaderLinkedToPrevious(OfficeHeaderFooterKind.Default));

                second.PageSetup.LinkHeaderToPrevious(OfficeHeaderFooterKind.Default, linked: false);
                Assert.False(second.PageSetup.IsHeaderLinkedToPrevious(OfficeHeaderFooterKind.Default));
                WordHeader own = second.PageSetup.GetHeader(OfficeHeaderFooterKind.Default)!;
                Assert.Equal("Shared header", own.Paragraphs[0].Text);
                own.Paragraphs[0].Text = "Second header";
                Assert.Equal("Shared header", document.Sections[0].PageSetup.Header.Paragraphs[0].Text);

                second.PageSetup.LinkFooterToPrevious(OfficeHeaderFooterKind.Default, linked: false);
                second.PageSetup.LinkFooterToPrevious(OfficeHeaderFooterKind.Default);
                Assert.True(second.PageSetup.IsFooterLinkedToPrevious(OfficeHeaderFooterKind.Default));
                Assert.Throws<InvalidOperationException>(() => document.Sections[0].PageSetup.LinkHeaderToPrevious(OfficeHeaderFooterKind.Default));
                saved = document.ToBytes();
            }

            using (var reloaded = WordDocument.Load(new MemoryStream(saved))) {
                Assert.Equal("Second header", reloaded.Sections[1].PageSetup.GetHeader(OfficeHeaderFooterKind.Default)!.Paragraphs[0].Text);
                Assert.True(reloaded.Sections[2].PageSetup.IsHeaderLinkedToPrevious(OfficeHeaderFooterKind.Default));

                reloaded.Sections[1].PageSetup.LinkHeaderToPrevious(OfficeHeaderFooterKind.Default);
                Assert.Null(reloaded.Sections[1].PageSetup.GetHeader(OfficeHeaderFooterKind.Default));
                saved = reloaded.ToBytes();
            }

            using var package = WordprocessingDocument.Open(new MemoryStream(saved), false);
            MainDocumentPart main = package.MainDocumentPart!;
            HeaderPart header = Assert.Single(main.HeaderParts);
            Assert.Equal("Shared header", header.Header.InnerText);
            Assert.Single(main.FooterParts);
            Assert.Single(main.Document.Descendants<HeaderReference>());
        }
        [Fact]
        public void UnlinkingAHeaderGivesItsCopyOwnBookmarks() {
            byte[] saved;
            using (var document = WordDocument.Create()) {
                document.AddParagraph("First section");
                document.Sections[0].PageSetup.Header.AddParagraph("Shared header").AddBookmark("HeaderMark");
                WordSection second = document.AddSection();
                second.AddParagraph("Second section");
                second.PageSetup.LinkHeaderToPrevious(OfficeHeaderFooterKind.Default, linked: false);
                // A bookmark added after unlinking doesn't reuse the identifier the copy was given.
                second.PageSetup.GetHeader(OfficeHeaderFooterKind.Default)!.Paragraphs[0].AddBookmark("NewMark");
                saved = document.ToBytes();
            }

            using var package = WordprocessingDocument.Open(new MemoryStream(saved), false);
            BookmarkStart[] bookmarks = package.MainDocumentPart!.HeaderParts
                .SelectMany(part => part.Header.Descendants<BookmarkStart>()).ToArray();
            Assert.Equal(3, bookmarks.Length);
            Assert.Equal(3, bookmarks.Select(bookmark => bookmark.Name!.Value).Distinct(StringComparer.OrdinalIgnoreCase).Count());
            Assert.Equal(3, bookmarks.Select(bookmark => bookmark.Id!.Value).Distinct().Count());
        }

        [Fact]
        public void UnlinkingAHeaderWithAPictureAndChartGivesTheCopyItsOwnIdentifiersAndChart() {
            byte[] saved;
            using (var document = WordDocument.Create()) {
                document.AddParagraph("First section");
                WordHeader shared = document.Sections[0].PageSetup.Header;
                shared.AddParagraph().AddImage(Path.Combine(_directoryWithImages, "EvotecLogo.png"));
                shared.AddParagraph().AddChart(OfficeChartType.ColumnClustered, new OfficeChartData(new[] { "A", "B" },
                    new[] { new OfficeSeries("Value", new[] { 1D, 2D }) }), new OfficeChartOptions { Title = "Original" });
                WordSection second = document.AddSection();
                second.AddParagraph("Second section");

                second.PageSetup.LinkHeaderToPrevious(OfficeHeaderFooterKind.Default, linked: false);
                WordHeader own = second.PageSetup.GetHeader(OfficeHeaderFooterKind.Default)!;
                own.Paragraphs.Select(paragraph => paragraph.Chart).Single(chart => chart != null)!.Title = "Changed";
                Assert.Equal("Original", shared.Paragraphs.Select(paragraph => paragraph.Chart).Single(chart => chart != null)!.Title);
                saved = document.ToBytes();
            }

            using var package = WordprocessingDocument.Open(new MemoryStream(saved), false);
            HeaderPart[] headers = package.MainDocumentPart!.HeaderParts.ToArray();
            Assert.Equal(2, headers.Length);
            uint[] drawingIds = headers.SelectMany(header => header.Header.Descendants<DocumentFormat.OpenXml.Drawing.Wordprocessing.DocProperties>())
                .Select(properties => properties.Id!.Value).ToArray();
            Assert.Equal(4, drawingIds.Length);
            Assert.Equal(4, drawingIds.Distinct().Count());
            ChartPart[] charts = headers.SelectMany(header => header.ChartParts).ToArray();
            Assert.Equal(2, charts.Length);
            Assert.Equal(2, charts.Select(chart => chart.EmbeddedPackagePart!.Uri).Distinct().Count());
            Assert.Single(charts, chart => chart.ChartSpace.InnerText.Contains("Changed"));
            Assert.Single(headers.SelectMany(header => header.ImageParts).Select(image => image.Uri).Distinct());
        }
    }
}
