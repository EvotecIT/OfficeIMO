namespace OfficeIMO.Word {
    /// <summary>
    /// Provides basic statistics for a <see cref="WordDocument"/> such as page, paragraph,
    /// word and image counts. Additional statistics like table or chart counts
    /// are also available.
    /// </summary>
    public sealed class WordDocumentStatistics {
        private readonly WordDocument _document;
        private readonly IReadOnlyList<WordParagraph>? _paragraphSnapshot;

        private string[]? _snapshotParagraphTexts;

        private IReadOnlyList<WordParagraph> ParagraphsForCounting => _paragraphSnapshot ?? _document.Paragraphs;

        // A snapshot counts words and both character totals from the same paragraph texts, so it reads them once.
        private IEnumerable<string> ParagraphTextsForCounting => _paragraphSnapshot == null
            ? ParagraphsForCounting.Select(paragraph => paragraph.Text)
            : _snapshotParagraphTexts ??= _paragraphSnapshot.Select(paragraph => paragraph.Text).ToArray();

        /// <summary>
        /// Initializes a new instance of the <see cref="WordDocumentStatistics"/> class.
        /// </summary>
        /// <param name="document">Parent document.</param>
        internal WordDocumentStatistics(WordDocument document) {
            _document = document;
            document.Statistics = this;
        }

        private WordDocumentStatistics(WordDocument document, IReadOnlyList<WordParagraph> paragraphSnapshot) {
            _document = document;
            _paragraphSnapshot = paragraphSnapshot;
        }

        /// <summary>Shares one paragraph traversal while building a detached snapshot without replacing the live counters.</summary>
        internal WordDocumentStatistics CaptureForSnapshot() => new WordDocumentStatistics(_document, _document.Paragraphs);

        /// <summary>
        /// Gets the number of pages in the document. After a field update with layout pagination
        /// (<see cref="WordFieldUpdateOptions.UseLayoutPagination"/>) this is the page count of that layout, until the
        /// document is edited again. Otherwise it is the count saved in the extended properties, or, when there is none,
        /// one page per section plus one per explicit page break.
        /// </summary>
        public int Pages {
            get {
                if (_document.LayoutPageCount is int laidOut) return laidOut;
                var pagesText = _document.ApplicationProperties?.Pages;
                if (!string.IsNullOrEmpty(pagesText) && int.TryParse(pagesText, out var pages)) {
                    return pages;
                }

                return ParagraphsForCounting.Count(paragraph => paragraph.IsPageBreak) + _document.Sections.Count;
            }
        }

        /// <summary>
        /// Gets the total number of paragraphs in the document.
        /// </summary>
        public int Paragraphs => ParagraphsForCounting.Count;

        /// <summary>
        /// Gets the total number of words in the document.
        /// </summary>
        public int Words {
            get {
                int? wordsProp = _document.ApplicationProperties?.Words;
                if (wordsProp.HasValue) return wordsProp.Value;

                int count = 0;
                foreach (var text in ParagraphTextsForCounting) {
                    if (!string.IsNullOrWhiteSpace(text)) {
                        count += text.Split(new[] { ' ', '\t', '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries).Length;
                    }
                }

                return count;
            }
        }

        /// <summary>
        /// Gets the total number of images in the document.
        /// </summary>
        public int Images => _document.Images.Count;

        /// <summary>
        /// Gets the total number of tables in the document.
        /// </summary>
        public int Tables => _document.TablesIncludingNestedTables.Count;

        /// <summary>
        /// Gets the total number of charts in the document.
        /// </summary>
        public int Charts => _document._ownedModel != null
            ? WordDocument.CountChartDrawings(OpenXml.WordPackageView.For(_document).Main?.Root.ModelChild("body") ?? default)
            : _document.Charts.Count;

        /// <summary>
        /// Gets the total number of shapes in the document.
        /// </summary>
        public int Shapes => _document.Shapes.Count;

        /// <summary>
        /// Gets the total number of bookmarks in the document.
        /// </summary>
        public int Bookmarks => _document.Bookmarks.Count;

        /// <summary>
        /// Gets the total number of lists in the document.
        /// </summary>
        public int Lists => _document.Lists.Count;

        /// <summary>
        /// Gets the total number of characters in the document (excluding spaces).
        /// </summary>
        public int Characters {
            get {
                var charText = _document.ApplicationProperties?.Characters;
                if (!string.IsNullOrEmpty(charText) && int.TryParse(charText, out var chars)) {
                    return chars;
                }

                return ParagraphTextsForCounting.Sum(text => text.Replace(" ", "").Length);
            }
        }

        /// <summary>
        /// Gets the total number of characters in the document including spaces.
        /// </summary>
        public int CharactersWithSpaces {
            get {
                var charText = _document.ApplicationProperties?.CharactersWithSpaces;
                if (!string.IsNullOrEmpty(charText) && int.TryParse(charText, out var chars)) {
                    return chars;
                }

                return ParagraphTextsForCounting.Sum(text => text.Length);
            }
        }
    }
}
