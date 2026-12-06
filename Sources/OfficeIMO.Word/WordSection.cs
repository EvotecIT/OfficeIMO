using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;
using System.Diagnostics;

namespace OfficeIMO.Word {
    /// <summary>
    /// Represents a section within a Word document.
    /// </summary>
    public sealed partial class WordSection {
        /// <summary>
        /// Provides a list of all elements within the section including paragraphs, tables, images, etc.
        /// </summary>
        public IReadOnlyList<WordElement> Elements => GetWordElements();

        /// <summary>
        /// Provides a list of all elements within the section including paragraphs, tables, images, etc.
        /// </summary>
        public IReadOnlyList<WordElement> ElementsByType => GetWordElementsByType();

        /// <summary>
        /// Provides a list of all paragraphs within the section
        /// </summary>
        public IReadOnlyList<WordParagraph> Paragraphs => GetParagraphsList();

        /// <summary>
        /// Provides a list of all paragraphs with page breaks within the section
        /// </summary>
        public IReadOnlyList<WordParagraph> ParagraphsPageBreaks {
            get { return Paragraphs.Where(p => p.IsPageBreak).ToList(); }
        }

        /// <summary>
        /// Provides a list of all paragraphs with breaks within the section
        /// </summary>
        public IReadOnlyList<WordParagraph> ParagraphsBreaks {
            get { return Paragraphs.Where(p => p.IsBreak).ToList(); }
        }

        internal List<WordParagraph> ParagraphsIsListItem {
            get { return Paragraphs.Where(p => p.IsListItem).ToList(); }
        }

        internal List<int> ParagraphListItemsNumbers {
            get {
                var listNumbers = new List<int>();
                var listItems = Paragraphs.Where(p => p.IsListItem).ToList();
                foreach (var item in listItems) {
                    if (item._listNumberId != null) {
                        listNumbers.Add(item._listNumberId.Value);
                    }
                }

                return listNumbers.Distinct().ToList();
            }
        }

        /// <summary>
        /// Provides a list of paragraphs that contain hyperlinks.
        /// </summary>
        public IReadOnlyList<WordParagraph> ParagraphsHyperLinks {
            get { return Paragraphs.Where(p => p.IsHyperLink).ToList(); }
        }

        /// <summary>
        /// Provides a list of paragraphs that contain fields.
        /// </summary>
        public IReadOnlyList<WordParagraph> ParagraphsFields {
            get { return Paragraphs.Where(p => p.IsField).ToList(); }
        }

        /// <summary>
        /// Provides a list of paragraphs that contain Bookmarks
        /// </summary>
        public IReadOnlyList<WordParagraph> ParagraphsBookmarks {
            get { return Paragraphs.Where(p => p.IsBookmark).ToList(); }
        }

        /// <summary>
        /// Provies a list of paragraphs that contain Equations
        /// </summary>
        public IReadOnlyList<WordParagraph> ParagraphsEquations {
            get { return Paragraphs.Where(p => p.IsEquation).ToList(); }
        }

        /// <summary>
        /// Provies a list of paragraphs that contain Tabs
        /// </summary>
        public IReadOnlyList<WordParagraph> ParagraphsTabs {
            get { return Paragraphs.Where(p => p.IsTab).ToList(); }
        }

        /// <summary>
        /// Provides a list of paragraphs that contain TabStops
        /// </summary>
        public IReadOnlyList<WordParagraph> ParagraphsTabStops {
            get { return Paragraphs.Where(p => p.TabStops.Count > 0).ToList(); }
        }

        /// <summary>
        /// Provides a list of paragraphs that contain Structured Document Tags
        /// </summary>
        public IReadOnlyList<WordParagraph> ParagraphsStructuredDocumentTags {
            get { return Paragraphs.Where(p => p.IsStructuredDocumentTag).ToList(); }
        }

        /// <summary>
        /// Provides a list of paragraphs that contain checkbox controls
        /// </summary>
        public IReadOnlyList<WordParagraph> ParagraphsCheckBoxes {
            get { return Paragraphs.Where(p => p.IsCheckBox).ToList(); }
        }

        /// <summary>
        /// Provides a list of paragraphs that contain date picker controls
        /// </summary>
        public IReadOnlyList<WordParagraph> ParagraphsDatePickers {
            get { return Paragraphs.Where(p => p.IsDatePicker).ToList(); }
        }

        /// <summary>
        /// Provides a list of paragraphs that contain dropdown list controls
        /// </summary>
        public IReadOnlyList<WordParagraph> ParagraphsDropDownLists {
            get { return Paragraphs.Where(p => p.IsDropDownList).ToList(); }
        }

        /// <summary>
        /// Provides a list of paragraphs that contain combo box controls
        /// </summary>
        public IReadOnlyList<WordParagraph> ParagraphsComboBoxes {
            get { return Paragraphs.Where(p => p.IsComboBox).ToList(); }
        }

        /// <summary>
        /// Provides a list of paragraphs that contain picture controls
        /// </summary>
        public IReadOnlyList<WordParagraph> ParagraphsPictureControls {
            get { return Paragraphs.Where(p => p.IsPictureControl).ToList(); }
        }

        /// <summary>
        /// Provides a list of paragraphs that contain repeating section controls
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
        /// Provides a list of paragraphs that contain embedded objects.
        /// </summary>
        public IReadOnlyList<WordParagraph> ParagraphsEmbeddedObjects {
            get { return Paragraphs.Where(p => p.IsEmbeddedObject).ToList(); }
        }

        /// <summary>
        /// Provides a list of paragraphs that contain charts.
        /// </summary>
        public IReadOnlyList<WordParagraph> ParagraphsCharts {
            get { return Paragraphs.Where(p => p.IsChart).ToList(); }
        }

        /// <summary>
        /// Provides a list of paragraphs that contain end notes.
        /// </summary>
        public IReadOnlyList<WordParagraph> ParagraphsEndNotes {
            get { return Paragraphs.Where(p => p.IsEndNote).ToList(); }
        }

        /// <summary>
        /// Provides a list of paragraphs that contain foot notes.
        /// </summary>
        public IReadOnlyList<WordParagraph> ParagraphsFootNotes {
            get { return Paragraphs.Where(p => p.IsFootNote).ToList(); }
        }

        /// <summary>
        /// Provides a list of paragraphs that contain text boxes.
        /// </summary>
        public IReadOnlyList<WordParagraph> ParagraphsTextBoxes {
            get { return Paragraphs.Where(p => p.IsTextBox).ToList(); }
        }

        /// <summary>
        /// Provides a list of paragraphs that contain shapes.
        /// </summary>
        public IReadOnlyList<WordParagraph> ParagraphsShapes {
            get { return Paragraphs.Where(p => p.IsShape).ToList(); }
        }

        /// <summary>
        /// Provides a list of paragraphs that contain SmartArt diagrams.
        /// </summary>
        public IReadOnlyList<WordParagraph> ParagraphsSmartArts {
            get { return Paragraphs.Where(p => p.IsSmartArt).ToList(); }
        }

        /// <summary>
        /// Gets all page break objects within the section.
        /// </summary>
        public IReadOnlyList<WordBreak> PageBreaks {
            get {
                List<WordBreak> list = new List<WordBreak>();
                var paragraphs = Paragraphs.Where(p => p.IsPageBreak).ToList();
                foreach (var paragraph in paragraphs) {
                    if (paragraph.PageBreak != null) {
                        list.Add(paragraph.PageBreak);
                    }
                }
                return list;
            }
        }

        /// <summary>
        /// Gets all charts contained in the section.
        /// </summary>
        public IReadOnlyList<WordChart> Charts {
            get {
                return _document.CollectCharts(GetSectionBodyChildNodes());
            }
        }

        /// <summary>
        /// Gets all line breaks within the section.
        /// </summary>
        public IReadOnlyList<WordBreak> Breaks {
            get {
                List<WordBreak> list = new List<WordBreak>();
                var paragraphs = Paragraphs.Where(p => p.IsBreak).ToList();
                foreach (var paragraph in paragraphs) {
                    if (paragraph.Break != null) {
                        list.Add(paragraph.Break);
                    }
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
                    if (paragraph.Image != null) {
                        list.Add(paragraph.Image);
                    }
                }
                return list;
            }
        }

        /// <summary>
        /// Gets all embedded objects within the section.
        /// </summary>
        public IReadOnlyList<WordEmbeddedObject> EmbeddedObjects {
            get {
                List<WordEmbeddedObject> list = new List<WordEmbeddedObject>();
                var paragraphs = Paragraphs.Where(p => p.IsEmbeddedObject).ToList();
                foreach (var paragraph in paragraphs) {
                    if (paragraph.EmbeddedObject != null) {
                        list.Add(paragraph.EmbeddedObject);
                    }
                }
                return list;
            }
        }
        /// <summary>
        /// Gets all bookmarks defined in the section.
        /// </summary>
        public IReadOnlyList<WordBookmark> Bookmarks {
            get {
                List<WordBookmark> list = new List<WordBookmark>();
                AddBookmarksFromParagraphs(Paragraphs, list);

                foreach (var table in Tables) {
                    AddBookmarksFromTable(table, list);
                }

                AddBookmarksFromHeaderFooter(Headers.Default, list);
                AddBookmarksFromHeaderFooter(Headers.First, list);
                AddBookmarksFromHeaderFooter(Headers.Even, list);
                AddBookmarksFromHeaderFooter(Footers.Default, list);
                AddBookmarksFromHeaderFooter(Footers.First, list);
                AddBookmarksFromHeaderFooter(Footers.Even, list);

                foreach (var footnote in FootNotes) {
                    AddBookmarksFromParagraphs(footnote.Paragraphs, list);
                }

                foreach (var endnote in EndNotes) {
                    AddBookmarksFromParagraphs(endnote.Paragraphs, list);
                }

                return list;
            }
        }

        private static void AddBookmarksFromParagraphs(IEnumerable<WordParagraph>? paragraphs, List<WordBookmark> list) {
            if (paragraphs == null) {
                return;
            }

            WordBookmark.Collect(paragraphs, list);
        }

        private static void AddBookmarksFromHeaderFooter(WordHeaderFooter? headerFooter, List<WordBookmark> list) {
            if (headerFooter == null) {
                return;
            }

            AddBookmarksFromParagraphs(headerFooter.Paragraphs, list);

            foreach (var table in headerFooter.Tables) {
                AddBookmarksFromTable(table, list);
            }
        }

        private static void AddBookmarksFromTable(WordTable table, List<WordBookmark> list) {
            AddBookmarksFromParagraphs(table.Paragraphs, list);

            foreach (var nestedTable in table.NestedTables) {
                AddBookmarksFromTable(nestedTable, list);
            }
        }

        /// <summary>
        /// Gets all fields within the section.
        /// </summary>
        public IReadOnlyList<WordField> Fields {
            get {
                List<WordField> list = new List<WordField>();
                var paragraphs = Paragraphs.Where(p => p.IsField).ToList();
                foreach (var paragraph in paragraphs) {
                    if (paragraph.Field != null) {
                        list.Add(paragraph.Field);
                    }
                }

                foreach (var table in Tables) {
                    AddFieldsFromTable(table, list);
                }
                return list;
            }
        }

        private static void AddFieldsFromTable(WordTable table, List<WordField> list) {
            foreach (var paragraph in table.Paragraphs.Where(p => p.IsField)) {
                if (paragraph.Field != null) {
                    list.Add(paragraph.Field);
                }
            }

            foreach (var nestedTable in table.NestedTables) {
                AddFieldsFromTable(nestedTable, list);
            }
        }

        /// <summary>
        /// Gets endnotes referenced in the section's body, including tables and content controls, in source order.
        /// </summary>
        public IReadOnlyList<WordEndNote> EndNotes {
            get {
                List<WordEndNote> list = new List<WordEndNote>();
                foreach (var note in EnumerateNoteReferences("endnoteReference")) {
                    list.Add(new WordEndNote(_document, note.Paragraph, note.Run, note.Reference));
                }
                return list;
            }
        }

        /// <summary>
        /// Gets footnotes referenced in the section's body, including tables and content controls, in source order.
        /// </summary>
        public IReadOnlyList<WordFootNote> FootNotes {
            get {
                List<WordFootNote> list = new List<WordFootNote>();
                foreach (var note in EnumerateNoteReferences("footnoteReference")) {
                    list.Add(new WordFootNote(_document, note.Paragraph, note.Run, note.Reference));
                }
                return list;
            }
        }

        /// <summary>
        /// Gets all hyperlinks within the section.
        /// </summary>
        public IReadOnlyList<WordHyperLink> HyperLinks => GetSectionHyperlinks();

        /// <summary>
        /// Gets all tab characters defined in the section.
        /// </summary>
        public IReadOnlyList<WordTabChar> Tabs {
            get {
                List<WordTabChar> list = new List<WordTabChar>();
                var paragraphs = Paragraphs.Where(p => p.IsTab).ToList();
                foreach (var paragraph in paragraphs) {
                    if (paragraph.Tab != null) {
                        list.Add(paragraph.Tab);
                    }
                }
                return list;
            }
        }


        /// <summary>
        /// Gets all text boxes within the section.
        /// </summary>
        public IReadOnlyList<WordTextBox> TextBoxes {
            get {
                List<WordTextBox> list = new List<WordTextBox>();
                foreach (var paragraph in Paragraphs)
                    list.AddRange(paragraph.GetTextBoxes());
                return list;
            }

        }

        /// <summary>
        /// Collection of shapes available within the section.
        /// </summary>
        public IReadOnlyList<WordShape> Shapes {
            get {
                List<WordShape> list = new List<WordShape>();
                foreach (var paragraph in Paragraphs) {
                    list.AddRange(paragraph.EnumerateShapes());
                }
                return list;
            }
        }

        /// <summary>
        /// Collection of SmartArt diagrams available within the section.
        /// </summary>
        public IReadOnlyList<WordSmartArt> SmartArts {
            get {
                List<WordSmartArt> list = new List<WordSmartArt>();
                var paragraphs = ParagraphsSmartArts;
                foreach (var paragraph in paragraphs) {
                    if (paragraph.SmartArt != null) {
                        list.Add(paragraph.SmartArt);
                    }
                }
                return list;
            }

        }

        /// <summary>
        /// Gets all equations within the section.
        /// </summary>
        public IReadOnlyList<WordEquation> Equations => WordEquation.Collect(_document, Paragraphs);

        /// <summary>
        /// Gets all structured document tags within the section.
        /// </summary>
        public IReadOnlyList<WordStructuredDocumentTag> StructuredDocumentTags => GetStructuredControls();

        /// <summary>Gets all checkbox content controls within the section.</summary>
        public IReadOnlyList<WordCheckBox> CheckBoxes => GetContentControlParagraphs()
            .Select(paragraph => paragraph.CheckBox).OfType<WordCheckBox>().ToList();

        /// <summary>Gets all date picker content controls within the section.</summary>
        public IReadOnlyList<WordDatePicker> DatePickers => GetContentControlParagraphs()
            .Select(paragraph => paragraph.DatePicker).OfType<WordDatePicker>().ToList();

        /// <summary>Gets all dropdown list content controls within the section.</summary>
        public IReadOnlyList<WordDropDownList> DropDownLists => GetContentControlParagraphs()
            .Select(paragraph => paragraph.DropDownList).OfType<WordDropDownList>().ToList();

        /// <summary>Gets all combo box content controls within the section.</summary>
        public IReadOnlyList<WordComboBox> ComboBoxes => GetContentControlParagraphs()
            .Select(paragraph => paragraph.ComboBox).OfType<WordComboBox>().ToList();

        /// <summary>Gets all picture content controls within the section.</summary>
        public IReadOnlyList<WordPictureControl> PictureControls => GetContentControlParagraphs()
            .Select(paragraph => paragraph.PictureControl).OfType<WordPictureControl>().ToList();

        /// <summary>Gets all repeating section content controls within the section.</summary>
        public IReadOnlyList<WordRepeatingSection> RepeatingSections => GetContentControlParagraphs()
            .Select(paragraph => paragraph.RepeatingSection).OfType<WordRepeatingSection>().ToList();

        private WordFooters _footers = new WordFooters();
        private WordHeaders _headers = new WordHeaders();

        internal WordFooters Footers {
            get {
                if (_document._ownedModel is { } model && _ownedSectionNode.Exists) ReadOwnedStories(model);
                return _footers;
            }
            set => _footers = value;
        }

        internal WordHeaders Headers {
            get {
                if (_document._ownedModel is { } model && _ownedSectionNode.Exists) ReadOwnedStories(model);
                return _headers;
            }
            set => _headers = value;
        }

        /// <summary>
        /// Provides access to page border settings for this section.
        /// </summary>
        public WordBorders Borders { get; internal set; } = null!;

        internal WordMargins _margins = null!;
        internal WordPageSizes _pageSizes = null!;
        private WordPageSetup? _pageSetup;

        /// <summary>
        /// Gets the page size, margins, orientation and running headers and footers of this section.
        /// </summary>
        [PowerForge.Fluent.FluentScope]
        public WordPageSetup PageSetup => _pageSetup ??= new WordPageSetup(this);

        /// <summary>
        /// Provides a list of all lists within the section
        /// </summary>
        public IReadOnlyList<WordList> Lists => GetLists();

        /// <summary>
        /// Provides a list of all tables within the section, excluding nested tables
        /// </summary>
        public IReadOnlyList<WordTable> Tables => GetTablesList();

        /// <summary>
        /// Provides a list of all embedded documents within the section
        /// </summary>
        public IReadOnlyList<WordEmbeddedDocument> EmbeddedDocuments => GetEmbeddedDocumentsList();

        /// <summary>
        /// Provides a list of all watermarks within the section, including
        /// any watermarks found in the section headers.
        /// </summary>
        public IReadOnlyList<WordWatermark> Watermarks {
            get {
                List<WordWatermark> list = ProjectWatermarks(_document, WordInlineCollections.SectionBlocks(this, _document));

                if (Headers.Default != null) list.AddRange(Headers.Default.Watermarks);
                if (Headers.Even != null) list.AddRange(Headers.Even.Watermarks);
                if (Headers.First != null) list.AddRange(Headers.First.Watermarks);

                return list;
            }
        }

        /// <summary>
        /// Provides a list of all tables within the section, including nested tables
        /// </summary>
        public IReadOnlyList<WordTable> TablesIncludingNestedTables {
            get {
                List<WordTable> list = new List<WordTable>();
                foreach (var table in Tables) {
                    list.Add(table);
                    // if (table.NestedTables.Count > 0) {
                    list.AddRange(table.NestedTables);
                    //}
                }
                return list;
            }
        }


        internal WordDocument _document = null!;

        internal bool DocumentOddEvenSettingEnabled {
            get {
                if (TryGetOwnedStorySettings(out OfficeXmlNode settings)) {
                    OfficeXmlNode owned = settings.Child(SectionNamespace, "evenAndOddHeaders");
                    return owned.Exists && (owned.Attribute(SectionNamespace, "val") is null or "true" or "1" or "on");
                }
                return false;
            }
        }

        /// <summary>
        /// Gets or sets a value indicating whether the gutter should be on the right for RTL pages.
        /// </summary>
        public bool RtlGutter {
            get {
                OfficeXmlNode gutter = SectionNode.Child(SectionNamespace, "rtlGutter");
                return gutter.Exists && (gutter.Attribute(SectionNamespace, "val") is null or "true" or "1" or "on");
            }
            set {
                OfficeXmlNode section = EditSectionNode();
                OfficeXmlNode gutter = section.Child(SectionNamespace, "rtlGutter");
                if (!value) {
                    if (gutter.Exists) gutter.Remove();
                    return;
                }
                if (gutter.IsNone) gutter = AddSectionChild(section, "rtlGutter");
                gutter.SetAttribute(SectionNamespace, "val", "true");
            }
        }
    }
}
