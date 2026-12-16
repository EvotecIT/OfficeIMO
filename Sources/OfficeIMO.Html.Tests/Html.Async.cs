using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word;
using OfficeIMO.Word.Html;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Html {
        [Fact]
        public async Task ToWordDocumentAsync_EqualsSync() {
            string html = "<p>Hello</p>";
            using var syncDoc = OfficeIMO.Html.HtmlConversionDocument.Parse(html).ToWord();
            using var asyncDoc = (await OfficeIMO.Html.HtmlConversionDocument.Parse(html).ToWordAsync()).Value;
            Assert.Equal(syncDoc.Paragraphs.Count, asyncDoc.Paragraphs.Count);
            Assert.Equal(syncDoc.Paragraphs.First().Text, asyncDoc.Paragraphs.First().Text);
        }

        [Fact]
        public async Task SaveAsHtmlAsync_EqualsSync() {
            using var doc = WordDocument.Create();
            doc.AddParagraph("Save test");
            string dir = Path.Combine(AppContext.BaseDirectory, "HtmlAsync");
            Directory.CreateDirectory(dir);
            string syncPath = Path.Combine(dir, "sync.html");
            string asyncPath = Path.Combine(dir, "async.html");
            if (File.Exists(syncPath)) File.Delete(syncPath);
            if (File.Exists(asyncPath)) File.Delete(asyncPath);

            doc.SaveAsHtml(syncPath);
            await doc.SaveAsHtmlAsync(asyncPath);

            string syncHtml = File.ReadAllText(syncPath);
            string asyncHtml = File.ReadAllText(asyncPath);
            Assert.Equal(syncHtml, asyncHtml);
        }

        [Fact]
        public async Task AddHtmlHeaderFooterAsync_EqualsSync() {
            using var docSync = WordDocument.Create();
            using var docAsync = WordDocument.Create();
            string fragment = "<p>Header</p>";
            docSync.Sections.Last().PageSetup.Header.AddHtml(OfficeIMO.Html.HtmlConversionDocument.Parse(fragment));
            var syncHeader = RequireSectionHeader(docSync, 0, OfficeHeaderFooterKind.Default);
            await docAsync.Sections.Last().PageSetup.Header.AddHtmlAsync(OfficeIMO.Html.HtmlConversionDocument.Parse(fragment));
            var asyncHeader = RequireSectionHeader(docAsync, 0, OfficeHeaderFooterKind.Default);
            Assert.Equal(syncHeader.Paragraphs[0].Text, asyncHeader.Paragraphs[0].Text);

            string footerFrag = "<p>Footer</p>";
            docSync.Sections.Last().PageSetup.Footer.AddHtml(OfficeIMO.Html.HtmlConversionDocument.Parse(footerFrag));
            var syncFooter = RequireSectionFooter(docSync, 0, OfficeHeaderFooterKind.Default);
            await docAsync.Sections.Last().PageSetup.Footer.AddHtmlAsync(OfficeIMO.Html.HtmlConversionDocument.Parse(footerFrag));
            var asyncFooter = RequireSectionFooter(docAsync, 0, OfficeHeaderFooterKind.Default);
            Assert.Equal(syncFooter.Paragraphs[0].Text, asyncFooter.Paragraphs[0].Text);
        }

        [Fact]
        public async Task Footer_AddHtmlAsync_InsertsIntoFirstFooter() {
            await AssertFooterCreatedAsync(OfficeHeaderFooterKind.First, "First footer fragment", doc => doc.PageSetup.DifferentFirstPage = true);
        }

        [Fact]
        public async Task Footer_AddHtmlAsync_InsertsIntoEvenFooter() {
            await AssertFooterCreatedAsync(OfficeHeaderFooterKind.Even, "Even footer fragment", doc => doc.PageSetup.DifferentOddAndEvenPages = true);
        }

        [Fact]
        public async Task Header_AddHtmlAsync_InsertsIntoFirstHeader() {
            await AssertHeaderCreatedAsync(OfficeHeaderFooterKind.First, "First header fragment", doc => doc.PageSetup.DifferentFirstPage = true);
        }

        [Fact]
        public async Task Header_AddHtmlAsync_InsertsIntoEvenHeader() {
            await AssertHeaderCreatedAsync(OfficeHeaderFooterKind.Even, "Even header fragment", doc => doc.PageSetup.DifferentOddAndEvenPages = true);
        }

        private static async Task AssertFooterCreatedAsync(OfficeHeaderFooterKind footerType, string expectedText, Action<WordDocument> configure) {
            using var doc = WordDocument.Create();
            configure(doc);

            string html = $"<p>{expectedText}</p>";
            await doc.Sections.Last().PageSetup.GetOrCreateFooter(footerType).AddHtmlAsync(OfficeIMO.Html.HtmlConversionDocument.Parse(html));

            int sectionIndex = doc.Sections.Count - 1;
            WordFooter footer = RequireSectionFooter(doc, sectionIndex, footerType);

            Assert.Same(footer, doc.Sections[sectionIndex].PageSetup.GetFooter(footerType));

            string innerText = GetFooterInnerText(doc, footerType);
            Assert.Contains(expectedText, innerText);
        }

        private static async Task AssertHeaderCreatedAsync(OfficeHeaderFooterKind headerType, string expectedText, Action<WordDocument> configure) {
            using var doc = WordDocument.Create();
            configure(doc);

            string html = $"<p>{expectedText}</p>";
            await doc.Sections.Last().PageSetup.GetOrCreateHeader(headerType).AddHtmlAsync(OfficeIMO.Html.HtmlConversionDocument.Parse(html));

            int sectionIndex = doc.Sections.Count - 1;
            WordHeader header = RequireSectionHeader(doc, sectionIndex, headerType);

            Assert.Same(header, doc.Sections[sectionIndex].PageSetup.GetHeader(headerType));

            string innerText = GetHeaderInnerText(doc, headerType);
            Assert.Contains(expectedText, innerText);
        }

        private static WordHeader RequireSectionHeader(WordDocument doc, int index, OfficeHeaderFooterKind type) {
            Assert.NotNull(doc);
            Assert.InRange(index, 0, doc.Sections.Count - 1);

            var section = doc.Sections[index];
            if (type == OfficeHeaderFooterKind.Default && section.PageSetup.GetHeader(OfficeHeaderFooterKind.Default) == null) {
                _ = section.PageSetup.Header;
            }

            if (type == OfficeHeaderFooterKind.Default) {
                return Assert.IsAssignableFrom<WordHeader>(section.PageSetup.GetHeader(OfficeHeaderFooterKind.Default));
            }

            if (type == OfficeHeaderFooterKind.Even) {
                return Assert.IsAssignableFrom<WordHeader>(section.PageSetup.GetHeader(OfficeHeaderFooterKind.Even));
            }

            if (type == OfficeHeaderFooterKind.First) {
                return Assert.IsAssignableFrom<WordHeader>(section.PageSetup.GetHeader(OfficeHeaderFooterKind.First));
            }

            throw new ArgumentOutOfRangeException(nameof(type), type, "Unsupported header type.");
        }

        private static WordFooter RequireSectionFooter(WordDocument doc, int index, OfficeHeaderFooterKind type) {
            Assert.NotNull(doc);
            Assert.InRange(index, 0, doc.Sections.Count - 1);

            var section = doc.Sections[index];
            if (type == OfficeHeaderFooterKind.Default && section.PageSetup.GetFooter(OfficeHeaderFooterKind.Default) == null) {
                _ = section.PageSetup.Header;
            }

            if (type == OfficeHeaderFooterKind.Default) {
                return Assert.IsAssignableFrom<WordFooter>(section.PageSetup.GetFooter(OfficeHeaderFooterKind.Default));
            }

            if (type == OfficeHeaderFooterKind.Even) {
                return Assert.IsAssignableFrom<WordFooter>(section.PageSetup.GetFooter(OfficeHeaderFooterKind.Even));
            }

            if (type == OfficeHeaderFooterKind.First) {
                return Assert.IsAssignableFrom<WordFooter>(section.PageSetup.GetFooter(OfficeHeaderFooterKind.First));
            }

            throw new ArgumentOutOfRangeException(nameof(type), type, "Unsupported footer type.");
        }



        private static string GetFooterInnerText(WordDocument doc, OfficeHeaderFooterKind footerType) {
            using var ms = new MemoryStream();
            doc.Save(ms);
            ms.Position = 0;

            using var package = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(ms, false);
            var body = package.MainDocumentPart?.Document?.Body ?? throw new InvalidOperationException("The saved document body is missing.");
            var sectionProperties = body.Descendants<SectionProperties>().LastOrDefault() ?? throw new InvalidOperationException("The document does not define section properties.");
            HeaderFooterValues openXmlFooterType = ToOpenXmlHeaderFooterType(footerType);

            FooterReference? footerReference = sectionProperties.Elements<FooterReference>().FirstOrDefault(reference =>
                footerType == OfficeHeaderFooterKind.Default
                    ? reference.Type == null || reference.Type.Value == openXmlFooterType
                    : reference.Type?.Value == openXmlFooterType);

            string footerPartId = footerReference?.Id?.Value
                ?? throw new InvalidOperationException($"The {footerType} footer reference could not be located in the saved document.");

            var footerPart = package.MainDocumentPart!.GetPartById(footerPartId) as DocumentFormat.OpenXml.Packaging.FooterPart
                ?? throw new InvalidOperationException("Unable to resolve the footer part from the document package.");

            return footerPart.Footer?.InnerText ?? string.Empty;
        }

        private static string GetHeaderInnerText(WordDocument doc, OfficeHeaderFooterKind headerType) {
            using var ms = new MemoryStream();
            doc.Save(ms);
            ms.Position = 0;

            using var package = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(ms, false);
            var body = package.MainDocumentPart?.Document?.Body ?? throw new InvalidOperationException("The saved document body is missing.");
            var sectionProperties = body.Descendants<SectionProperties>().LastOrDefault() ?? throw new InvalidOperationException("The document does not define section properties.");
            HeaderFooterValues openXmlHeaderType = ToOpenXmlHeaderFooterType(headerType);

            HeaderReference? headerReference = sectionProperties.Elements<HeaderReference>().FirstOrDefault(reference =>
                headerType == OfficeHeaderFooterKind.Default
                    ? reference.Type == null || reference.Type.Value == openXmlHeaderType
                    : reference.Type?.Value == openXmlHeaderType);

            string headerPartId = headerReference?.Id?.Value
                ?? throw new InvalidOperationException($"The {headerType} header reference could not be located in the saved document.");

            var headerPart = package.MainDocumentPart!.GetPartById(headerPartId) as DocumentFormat.OpenXml.Packaging.HeaderPart
                ?? throw new InvalidOperationException("Unable to resolve the header part from the document package.");

            return headerPart.Header?.InnerText ?? string.Empty;
        }

        private static HeaderFooterValues ToOpenXmlHeaderFooterType(OfficeHeaderFooterKind type) => type switch {
            OfficeHeaderFooterKind.Default => HeaderFooterValues.Default,
            OfficeHeaderFooterKind.First => HeaderFooterValues.First,
            OfficeHeaderFooterKind.Even => HeaderFooterValues.Even,
            _ => throw new ArgumentOutOfRangeException(nameof(type), type, "Unsupported header/footer type.")
        };

        [Fact]
        public async Task AsyncMethods_CanBeCancelled() {
            using var doc = WordDocument.Create();
            var cts = new CancellationTokenSource();
            cts.Cancel();
            await Assert.ThrowsAnyAsync<OperationCanceledException>(() => OfficeIMO.Html.HtmlConversionDocument.Parse("<p>a</p>").ToWordAsync(cancellationToken: cts.Token));
            await Assert.ThrowsAnyAsync<OperationCanceledException>(() => doc.SaveAsHtmlAsync("foo.html", cancellationToken: cts.Token));
            await Assert.ThrowsAnyAsync<OperationCanceledException>(() => doc.Sections.Last().PageSetup.Header.AddHtmlAsync(OfficeIMO.Html.HtmlConversionDocument.Parse("<p>h</p>"), cancellationToken: cts.Token));
            await Assert.ThrowsAnyAsync<OperationCanceledException>(() => doc.Sections.Last().PageSetup.Footer.AddHtmlAsync(OfficeIMO.Html.HtmlConversionDocument.Parse("<p>f</p>"), cancellationToken: cts.Token));
        }
    }
}
