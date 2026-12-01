using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Word {
    // Represents the shared functionality for headers and footers and
    // provides methods to manipulate their content.
    public partial class WordHeaderFooter {
        internal List<WordParagraph> AppendSdkPageNumberTemplate(WordDocument document, string templateName) {
            SdtBlock block = WordEmbeddedMarkup.CreateBuildingBlock(WordEmbeddedMarkup.PageNumbers, templateName, "style");
            document.EnsureContentStyleDefinitions(block);
            document.AssignNewSdtIds(OfficeXmlNode.FromSdk(block));
            WordDrawingIdAllocator.Reassign(document, block);
            WordPageNumber.DeclareGalleryNamespaces(OfficeXmlNode.FromSdk(block));
            List<WordParagraph> paragraphs = WordSection.ConvertParagraphsToWordParagraphs(document,
                block.SdtContentBlock!.Elements<Paragraph>());
            OpenXmlCompositeElement? story = (OpenXmlCompositeElement?)_header ?? _footer;
            story?.Append(block);
            return paragraphs;
        }

        /// <summary>
        /// Adds a new paragraph with the specified text to the header or footer.
        /// </summary>
        /// <param name="text">Paragraph text.</param>
        /// <returns>The created <see cref="WordParagraph"/> instance.</returns>
        public WordParagraph AddParagraph(string text) {
            var paragraph = AddParagraph();
            paragraph.Text = text;
            return paragraph;
        }

        /// <summary>
        /// Creates an empty paragraph and appends it to the header or footer.
        /// </summary>
        /// <param name="newRun">Specifies whether a new run should be started.</param>
        /// <returns>The created <see cref="WordParagraph"/> instance.</returns>
        public WordParagraph AddParagraph(bool newRun = false) {
            if (AddOwnedStoryParagraph(newRun) is { } owned) return owned;
            var wordParagraph = new WordParagraph(_document, newParagraph: true, newRun: newRun);
            if (_footer != null) {
                _footer.Append(wordParagraph._paragraph);
            } else if (_header != null) {
                _header.Append(wordParagraph._paragraph);
            }
            wordParagraph.Parent = this;
            return wordParagraph;
        }

        /// <summary>
        /// Adds a hyperlink pointing to an external URI.
        /// </summary>
        /// <param name="text">Display text for the hyperlink.</param>
        /// <param name="uri">Destination URI.</param>
        /// <param name="addStyle">Whether to apply hyperlink style.</param>
        /// <param name="tooltip">Tooltip text for the link.</param>
        /// <param name="history">Whether to mark the link as visited.</param>
        /// <returns>The created <see cref="WordHyperLink"/>.</returns>
        public WordHyperLink AddHyperLink(string text, Uri uri, bool addStyle = false, string tooltip = "", bool history = true) {
            return this.AddParagraph().AddHyperLink(text, uri, addStyle, tooltip, history);
        }

        /// <summary>
        /// Adds an internal hyperlink to a bookmark within the document.
        /// </summary>
        /// <param name="text">Display text for the hyperlink.</param>
        /// <param name="anchor">Bookmark to link to.</param>
        /// <param name="addStyle">Whether to apply hyperlink style.</param>
        /// <param name="tooltip">Tooltip text for the link.</param>
        /// <param name="history">Whether to mark the link as visited.</param>
        /// <returns>The created <see cref="WordHyperLink"/>.</returns>
        public WordHyperLink AddHyperLink(string text, string anchor, bool addStyle = false, string tooltip = "", bool history = true) {
            return this.AddParagraph().AddHyperLink(text, anchor, addStyle, tooltip, history);
        }

        /// <summary>
        /// Adds a horizontal line to the header or footer.
        /// </summary>
        /// <param name="lineType">Border style of the line.</param>
        /// <param name="color">Color of the line.</param>
        /// <param name="size">Thickness of the line.</param>
        /// <param name="space">Spacing above and below the line.</param>
        /// <returns>The created <see cref="WordParagraph"/> instance.</returns>
        public WordParagraph AddHorizontalLine(WordBorderStyle? lineType = null, OfficeIMO.OfficeColor? color = null, uint size = 12, uint space = 1) {
            lineType ??= WordBorderStyle.Single;
            return this.AddParagraph().AddHorizontalLine(lineType.Value, color, size, space);
        }

        /// <summary>
        /// Adds a bookmark at the current location.
        /// </summary>
        /// <param name="bookmarkName">Name of the bookmark.</param>
        /// <returns>The created <see cref="WordBookmark"/>.</returns>
        public WordBookmark AddBookmark(string bookmarkName) {
            return this.AddParagraph().AddBookmark(bookmarkName);
        }

        /// <summary>
        /// Adds a field to the header or footer.
        /// </summary>
        /// <param name="wordFieldType">Type of field to insert.</param>
        /// <param name="wordFieldFormat">Optional field format.</param>
        /// <param name="customFormat">Custom format string for date or time fields.</param>
        /// <param name="advanced">Whether to use advanced formatting.</param>
        /// <returns>The created <see cref="WordField"/>.</returns>
        public WordField AddField(WordFieldType wordFieldType, WordFieldFormat? wordFieldFormat = null, string? customFormat = null, bool advanced = false) {
            return this.AddParagraph().AddField(wordFieldType, wordFieldFormat, customFormat, advanced);
        }

        /// <summary>
        /// Inserts a field represented by a <see cref="WordFieldCode"/>.
        /// </summary>
        /// <param name="fieldCode">Field code instance.</param>
        /// <param name="wordFieldFormat">Optional field format.</param>
        /// <param name="customFormat">Custom format string for date or time fields.</param>
        /// <param name="advanced">Whether to use advanced formatting.</param>
        /// <returns>The created <see cref="WordField"/>.</returns>
        public WordField AddField(WordFieldCode fieldCode, WordFieldFormat? wordFieldFormat = null, string? customFormat = null, bool advanced = false) {
            return this.AddParagraph().AddField(fieldCode, wordFieldFormat, customFormat, advanced);
        }

        /// <summary>
        /// Inserts a field constructed with <see cref="WordFieldBuilder"/>.
        /// </summary>
        /// <param name="builder">Field builder instance.</param>
        /// <param name="advanced">Whether to use advanced formatting.</param>
        /// <returns>The created <see cref="WordField"/>.</returns>
        public WordField AddField(WordFieldBuilder builder, bool advanced = false) {
            return this.AddParagraph().AddField(builder, advanced);
        }

        /// <summary>
        /// Inserts a page number field.
        /// </summary>
        /// <param name="includeTotalPages">Include total pages in the display.</param>
        /// <param name="format">Optional number format.</param>
        /// <param name="separator">Separator used when total pages are included.</param>
        /// <returns>The created <see cref="WordParagraph"/> instance.</returns>
        public WordParagraph AddPageNumber(bool includeTotalPages = false, WordFieldFormat? format = null, string separator = " of ") {
            return this.AddParagraph().AddPageNumber(includeTotalPages, format, separator);
        }

        /// <summary>
        /// Creates a table and appends it to the header or footer.
        /// </summary>
        /// <param name="rows">Number of rows.</param>
        /// <param name="columns">Number of columns.</param>
        /// <param name="tableStyle">Table style to apply.</param>
        /// <returns>The created <see cref="WordTable"/>.</returns>
        public WordTable AddTable(int rows, int columns, WordTableStyle tableStyle = WordTableStyle.TableGrid) {
            OfficeXmlNode story = StoryRoot;
            if (story.IsNone) throw new InvalidOperationException("No header or footer is available.");
            if (story.Tree is { } tree) TrackOwnedParagraphs(tree);
            return WordTable.InsertAuthoredTable(_document, story, WordTableXml.TerminalExtension(story),
                rows, columns, tableStyle);
        }

        /// <summary>
        /// Creates a list with the specified style.
        /// </summary>
        /// <param name="style">List style to apply.</param>
        /// <returns>The created <see cref="WordList"/>.</returns>
        public WordList AddList(WordListStyle style) {
            WordList wordList = new WordList(this._document, this);
            wordList.AddList(style);
            return wordList;
        }
    }
}
