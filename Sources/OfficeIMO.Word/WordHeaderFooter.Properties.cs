using OfficeIMO.Word.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Word {
    /// <summary>
    /// Represents the shared functionality for headers and footers and
    /// exposes their content through various collections.
    /// </summary>
    public abstract partial class WordHeaderFooter {
        private protected string? _id;

        /// <summary>
        /// Parent <see cref="WordDocument"/> instance this header or footer belongs to.
        /// </summary>
        private protected WordDocument _document = null!;

        private protected WordHeaderFooter() {
        }

        /// <summary>
        /// Gets the parent document for internal renderers that need native OpenXML traversal.
        /// </summary>
        internal WordDocument Document => _document;

        /// <summary>
        /// Gets all paragraphs contained in the header or footer.
        /// </summary>
        public IReadOnlyList<WordParagraph> Paragraphs {
            get {
                return ReadOwnedStoryParagraphs() ?? new List<WordParagraph>();
            }
        }

        /// <summary>
        /// Gets the direct child elements contained in the header or footer in document order.
        /// </summary>
        public IReadOnlyList<WordElement> Elements => GetWordElements();

        /// <summary>
        /// Gets all tables contained in the header or footer.
        /// </summary>
        public IReadOnlyList<WordTable> Tables {
            get {
                return WordSection.ConvertTableToWordTable(_document, StoryChildren("tbl"));
            }
        }

        /// <summary>
        /// Gets all text boxes contained in the header or footer.
        /// </summary>
        public IReadOnlyList<WordTextBox> TextBoxes {
            get {
                var list = new List<WordTextBox>();
                foreach (var paragraph in Paragraphs)
                    list.AddRange(paragraph.GetTextBoxes());

                return list;
            }
        }

        /// <summary>
        /// Gets paragraphs that contain a page break.
        /// </summary>
        public IReadOnlyList<WordParagraph> ParagraphsPageBreaks {
            get { return Paragraphs.Where(p => p.IsPageBreak).ToList(); }
        }

        /// <summary>
        /// Gets paragraphs that contain a hyperlink.
        /// </summary>
        public IReadOnlyList<WordParagraph> ParagraphsHyperlinks {
            get { return Paragraphs.Where(p => p.IsHyperlink).ToList(); }
        }

        /// <summary>
        /// Gets paragraphs that contain a field.
        /// </summary>
        public IReadOnlyList<WordParagraph> ParagraphsFields {
            get { return Paragraphs.Where(p => p.IsField).ToList(); }
        }

        /// <summary>
        /// Gets paragraphs that contain a bookmark.
        /// </summary>
        public IReadOnlyList<WordParagraph> ParagraphsBookmarks {
            get { return Paragraphs.Where(p => p.IsBookmark).ToList(); }
        }

        /// <summary>
        /// Gets paragraphs that contain an equation.
        /// </summary>
        public IReadOnlyList<WordParagraph> ParagraphsEquations {
            get { return Paragraphs.Where(p => p.IsEquation).ToList(); }
        }

        /// <summary>
        /// Provides a list of paragraphs that contain Structured Document Tags
        /// </summary>
        public IReadOnlyList<WordParagraph> ParagraphsStructuredDocumentTags {
            get { return Paragraphs.Where(p => p.IsStructuredDocumentTag).ToList(); }
        }

        /// <summary>
        /// Gets paragraphs that contain a check box.
        /// </summary>
        public IReadOnlyList<WordParagraph> ParagraphsCheckBoxes {
            get { return Paragraphs.Where(p => p.IsCheckBox).ToList(); }
        }

        /// <summary>
        /// Gets paragraphs that contain a date picker control.
        /// </summary>
        public IReadOnlyList<WordParagraph> ParagraphsDatePickers {
            get { return Paragraphs.Where(p => p.IsDatePicker).ToList(); }
        }

        /// <summary>
        /// Gets paragraphs that contain a dropdown list control.
        /// </summary>
        public IReadOnlyList<WordParagraph> ParagraphsDropDownLists {
            get { return Paragraphs.Where(p => p.IsDropDownList).ToList(); }
        }

        /// <summary>
        /// Gets paragraphs that contain a repeating section control.
        /// </summary>
        public IReadOnlyList<WordParagraph> ParagraphsRepeatingSections {
            get { return Paragraphs.Where(p => p.IsRepeatingSection).ToList(); }
        }
        /// <summary>
        /// Provides a list of paragraphs that contain Image
        /// </summary>
        public IReadOnlyList<WordParagraph> ParagraphsImages {
            get { return Paragraphs.Where(p => p.IsImage).ToList(); }
        }

        /// <summary>
        /// Provides a list of paragraphs that contain SmartArt diagrams.
        /// </summary>
        public IReadOnlyList<WordParagraph> ParagraphsSmartArts {
            get { return Paragraphs.Where(p => p.IsSmartArt).ToList(); }
        }

        /// <summary>
        /// Gets the page breaks contained in the header or footer.
        /// </summary>
        public IReadOnlyList<WordBreak> PageBreaks {
            get {
                List<WordBreak> list = new List<WordBreak>();
                var paragraphs = Paragraphs.Where(p => p.IsPageBreak).ToList();
                foreach (var paragraph in paragraphs) {
                    var pb = paragraph.PageBreak;
                    if (pb != null) list.Add(pb);
                }

                return list;
            }
        }

        /// <summary>
        /// Exposes Images in their Image form for easy access (saving, modifying)
        /// </summary>
        public IReadOnlyList<WordImage> Images {
            get {
                List<WordImage> list = new List<WordImage>();
                var paragraphs = Paragraphs.Where(p => p.IsImage).ToList();
                foreach (var paragraph in paragraphs) {
                    var img = paragraph.Image;
                    if (img != null) list.Add(img);
                }

                return list;
            }
        }

        private List<WordElement> GetWordElements() {
            const int W = RunningStoryNamespace;
            var elements = new List<WordElement>();
            OfficeXmlNode container = StoryRoot;
            if (container.Tree is { } tree) TrackOwnedParagraphs(tree);
            if (container.IsNone) {
                return elements;
            }

            foreach (OfficeXmlNode element in WordInlineCollections.FlattenBlocks(container.Elements(), expandControls: false)) {
                // The typed walk this replaces never matched children the package holds untyped.
                if (!element.IsModelElement()) continue;
                if (element.Is(W, "p")) {
                    elements.AddRange(_document.ConvertParagraphNodeToWordParagraphs(element));
                } else if (element.Is(W, "altChunk")) {
                    elements.Add(new WordEmbeddedDocument(_document, element));
                } else if (WordConverterNodes.IsBlockContentControl(element)) {
                    elements.Add(WordSection.ConvertStdBlockToWordElements(_document, element));
                } else if (element.Is(W, "tbl")) {
                    elements.Add(new WordTable(_document, element));
                }
            }

            return elements;
        }

        /// <summary>The direct model children with this name of the header or footer.</summary>
        private List<OfficeXmlNode> StoryChildren(string name) {
            var children = new List<OfficeXmlNode>();
            OfficeXmlNode root = StoryRoot;
            if (root.Tree is { } tree) TrackOwnedParagraphs(tree);
            foreach (OfficeXmlNode child in root.Children(RunningStoryNamespace, name)) {
                if (child.IsModelElement()) children.Add(child);
            }
            return children;
        }

        /// <summary>
        /// Gets the SmartArt diagrams contained in the header or footer.
        /// </summary>
        public IReadOnlyList<WordSmartArt> SmartArts {
            get {
                List<WordSmartArt> list = new List<WordSmartArt>();
                var paragraphs = Paragraphs.Where(p => p.IsSmartArt).ToList();
                foreach (var paragraph in paragraphs) {
                    var sa = paragraph.SmartArt;
                    if (sa != null) list.Add(sa);
                }
                return list;
            }
        }

        /// <summary>
        /// Gets the bookmarks contained in the header or footer.
        /// </summary>
        public IReadOnlyList<WordBookmark> Bookmarks {
            get {
                List<WordBookmark> list = new List<WordBookmark>();
                var visitedParagraphs = new HashSet<OfficeXmlNode>();
                foreach (var paragraph in Paragraphs) {
                    OfficeXmlNode paragraphNode = paragraph.ParagraphNode;
                    if (!visitedParagraphs.Add(paragraphNode)) {
                        continue;
                    }

                    foreach (OfficeXmlNode bookmarkStart in paragraphNode.Descendants(RunningStoryNamespace, "bookmarkStart")) {
                        if (!bookmarkStart.IsModelElement()) continue;
                        list.Add(new WordBookmark(paragraph._document, paragraphNode, bookmarkStart));
                    }
                }

                return list;
            }
        }

        /// <summary>
        /// Gets the fields contained in the header or footer.
        /// </summary>
        public IReadOnlyList<WordField> Fields {
            get {
                if (ReadOwnedStoryFields() is { } owned) return owned;
                List<WordField> list = new List<WordField>();
                var paragraphs = Paragraphs.Where(p => p.IsField).ToList();
                foreach (var paragraph in paragraphs) {
                    var f = paragraph.Field;
                    if (f != null) list.Add(f);
                }

                foreach (var table in Tables) {
                    AddFieldsFromTable(table, list);
                }

                return list;
            }
        }

        private static void AddFieldsFromTable(WordTable table, List<WordField> list) {
            foreach (var paragraph in table.Paragraphs.Where(p => p.IsField)) {
                var field = paragraph.Field;
                if (field != null) {
                    list.Add(field);
                }
            }

            foreach (var nestedTable in table.NestedTables) {
                AddFieldsFromTable(nestedTable, list);
            }
        }

        /// <summary>
        /// Gets the hyperlinks contained in the header or footer.
        /// </summary>
        public IReadOnlyList<WordHyperlink> Hyperlinks {
            get {
                List<WordHyperlink> list = new List<WordHyperlink>();
                var paragraphs = Paragraphs.Where(p => p.IsHyperlink).ToList();
                foreach (var paragraph in paragraphs) {
                    var hl = paragraph.Hyperlink;
                    if (hl != null) list.Add(hl);
                }

                return list;
            }
        }

        /// <summary>
        /// Gets the equations contained in the header or footer.
        /// </summary>
        public IReadOnlyList<WordEquation> Equations {
            get {
                List<WordEquation> list = new List<WordEquation>();
                var paragraphs = Paragraphs.Where(p => p.IsEquation).ToList();
                foreach (var paragraph in paragraphs) {
                    var eq = paragraph.Equation;
                    if (eq != null) list.Add(eq);
                }

                return list;
            }
        }

        /// <summary>
        /// Gets the structured document tags contained in the header or footer.
        /// </summary>
        public IReadOnlyList<WordStructuredDocumentTag> StructuredDocumentTags => GetInlineControlParagraphs()
            .Select(paragraph => paragraph.StructuredDocumentTag).OfType<WordStructuredDocumentTag>().ToList();

        /// <summary>Gets the check boxes in the header or footer.</summary>
        public IReadOnlyList<WordCheckBox> CheckBoxes => GetInlineControlParagraphs()
            .Select(paragraph => paragraph.CheckBox).OfType<WordCheckBox>().ToList();

        /// <summary>Gets the date pickers in the header or footer.</summary>
        public IReadOnlyList<WordDatePicker> DatePickers => GetInlineControlParagraphs()
            .Select(paragraph => paragraph.DatePicker).OfType<WordDatePicker>().ToList();

        /// <summary>Gets the dropdown lists in the header or footer.</summary>
        public IReadOnlyList<WordDropDownList> DropDownLists => GetInlineControlParagraphs()
            .Select(paragraph => paragraph.DropDownList).OfType<WordDropDownList>().ToList();

        /// <summary>Gets the repeating sections in the header or footer.</summary>
        public IReadOnlyList<WordRepeatingSection> RepeatingSections => GetInlineControlParagraphs()
            .Select(paragraph => paragraph.RepeatingSection).OfType<WordRepeatingSection>().ToList();

        private IEnumerable<WordParagraph> GetInlineControlParagraphs() {
            OfficeXmlNode story = StoryRoot;
            if (story.Tree is { } tree) TrackOwnedParagraphs(tree);
            return WordInlineCollections.Controls(_document, story.WElements("p"));
        }

        /// <summary>
        /// Gets the watermarks contained in the header or footer.
        /// </summary>
        public IReadOnlyList<WordWatermark> Watermarks {
            get {
                OfficeXmlNode story = StoryRoot;
                if (story.Tree is { } tree) TrackOwnedParagraphs(tree);
                return WordSection.ProjectWatermarks(_document, story.SelectedChildren());
            }
        }

    }
}
