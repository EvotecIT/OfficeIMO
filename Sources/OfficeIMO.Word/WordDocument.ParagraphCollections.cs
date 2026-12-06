using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word {
    public partial class WordDocument {
        /// <summary>
        /// Returns all paragraphs from every section of the document.
        /// </summary>
        public IReadOnlyList<WordParagraph> Paragraphs {
            get {
                if (_ownedModel is { } model) return WordOwnedParagraphs.CollectStory(this, model.Document, model.Body);
                return WordSection.GetParagraphsOfAllSections(this);
            }
        }

        /// <summary>
        /// Returns paragraphs that contain page breaks.
        /// </summary>
        public IReadOnlyList<WordParagraph> ParagraphsPageBreaks {
            get {
                return Paragraphs.Where(p => p.IsPageBreak).ToList();
            }
        }

        /// <summary>
        /// Returns paragraphs that contain any break elements.
        /// </summary>
        public IReadOnlyList<WordParagraph> ParagraphsBreaks {
            get {
                return Paragraphs.Where(p => p.IsBreak).ToList();
            }
        }

        /// <summary>
        /// Returns paragraphs that include hyperlinks.
        /// </summary>
        public IReadOnlyList<WordParagraph> ParagraphsHyperLinks {
            get {
                return Paragraphs.Where(p => p.IsHyperLink).ToList();
            }
        }

        /// <summary>
        /// Returns paragraphs that contain tab characters.
        /// </summary>
        public IReadOnlyList<WordParagraph> ParagraphsTabs {
            get {
                return Paragraphs.Where(p => p.IsTab).ToList();
            }
        }

        /// <summary>
        /// Returns paragraphs that define tab stops.
        /// </summary>
        public IReadOnlyList<WordParagraph> ParagraphsTabStops {
            get {
                return Paragraphs.Where(p => p.TabStops.Count > 0).ToList();
            }
        }

        /// <summary>
        /// Returns paragraphs that include fields.
        /// </summary>
        public IReadOnlyList<WordParagraph> ParagraphsFields {
            get {
                return WordSection.EnumerateParagraphsOfAllSections(this).Where(p => p.IsField).ToList();
            }
        }

        /// <summary>
        /// Returns paragraphs that contain bookmarks.
        /// </summary>
        public IReadOnlyList<WordParagraph> ParagraphsBookmarks {
            get {
                return WordSection.EnumerateParagraphsOfAllSections(this).Where(p => p.IsBookmark).ToList();
            }
        }

        /// <summary>
        /// Returns paragraphs containing equations.
        /// </summary>
        public IReadOnlyList<WordParagraph> ParagraphsEquations {
            get {
                return Paragraphs.Where(p => p.IsEquation).ToList();
            }
        }

        /// <summary>
        /// Returns paragraphs that host structured document tags.
        /// </summary>
        public IReadOnlyList<WordParagraph> ParagraphsStructuredDocumentTags {
            get {
                return Paragraphs.Where(p => p.IsStructuredDocumentTag).ToList();
            }
        }

        /// <summary>
        /// Returns paragraphs that contain check boxes.
        /// </summary>
        public IReadOnlyList<WordParagraph> ParagraphsCheckBoxes {
            get {
                return Paragraphs.Where(p => p.IsCheckBox).ToList();
            }
        }

        /// <summary>
        /// Returns paragraphs that contain date picker controls.
        /// </summary>
        public IReadOnlyList<WordParagraph> ParagraphsDatePickers {
            get {
                return Paragraphs.Where(p => p.IsDatePicker).ToList();
            }
        }

        /// <summary>
        /// Returns paragraphs that contain dropdown list controls.
        /// </summary>
        public IReadOnlyList<WordParagraph> ParagraphsDropDownLists {
            get {
                return Paragraphs.Where(p => p.IsDropDownList).ToList();
            }
        }

        /// <summary>
        /// Returns paragraphs that contain combo box controls.
        /// </summary>
        public IReadOnlyList<WordParagraph> ParagraphsComboBoxes {
            get {
                return Paragraphs.Where(p => p.IsComboBox).ToList();
            }
        }

        /// <summary>
        /// Returns paragraphs that contain picture controls.
        /// </summary>
        public IReadOnlyList<WordParagraph> ParagraphsPictureControls {
            get {
                return Paragraphs.Where(p => p.IsPictureControl).ToList();
            }
        }

        /// <summary>
        /// Returns paragraphs that contain repeating section controls.
        /// </summary>
        public IReadOnlyList<WordParagraph> ParagraphsRepeatingSections {
            get {
                return Paragraphs.Where(p => p.IsRepeatingSection).ToList();
            }
        }
        /// <summary>
        /// Returns paragraphs with embedded charts.
        /// </summary>
        public IReadOnlyList<WordParagraph> ParagraphsCharts {
            get {
                return EnumerateBodyParagraphs().Where(p => p.IsChart).ToList();
            }
        }

        /// <summary>
        /// Returns paragraphs referencing endnotes.
        /// </summary>
        public IReadOnlyList<WordParagraph> ParagraphsEndNotes {
            get {
                return WordSection.EnumerateParagraphsOfAllSections(this).Where(p => p.IsEndNote).ToList();
            }
        }

        /// <summary>
        /// Returns paragraphs that contain text boxes.
        /// </summary>
        public IReadOnlyList<WordParagraph> ParagraphsTextBoxes {
            get {
                return WordInlineCollections.Runs(this, WordInlineCollections.Body(this).WElements("p")).Where(p => p.IsTextBox).ToList();
            }
        }

        /// <summary>
        /// Provides a list of paragraphs that contain shapes.
        /// </summary>
        public IReadOnlyList<WordParagraph> ParagraphsShapes {
            get {
                return WordInlineCollections.Runs(this, WordInlineCollections.Body(this).WElements("p")).Where(p => p.IsShape).ToList();
            }
        }

        /// <summary>
        /// Returns paragraphs that contain SmartArt diagrams.
        /// </summary>
        public IReadOnlyList<WordParagraph> ParagraphsSmartArts {
            get {
                return WordSection.EnumerateParagraphsOfAllSections(this).Where(p => p.IsSmartArt).ToList();
            }
        }

        /// <summary>
        /// Returns paragraphs containing embedded objects.
        /// </summary>
        public IReadOnlyList<WordParagraph> ParagraphsEmbeddedObjects {
            get {
                return WordSection.EnumerateParagraphsOfAllSections(this).Where(p => p.IsEmbeddedObject).ToList();
            }
        }

        /// <summary>
        /// Returns paragraphs referencing footnotes.
        /// </summary>
        public IReadOnlyList<WordParagraph> ParagraphsFootNotes {
            get {
                return WordSection.EnumerateParagraphsOfAllSections(this).Where(p => p.IsFootNote).ToList();
            }
        }
    }
}
