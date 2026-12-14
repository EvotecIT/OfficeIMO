using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;
using System.Reflection;
using System.Xml.Linq;

namespace OfficeIMO.Word {
    // Contains public methods for editing paragraphs.
    public partial class WordParagraph {
        // Should author and initials be made optional or should the user handle that with ""?
        /// <summary>
        /// Add a comment to paragraph
        /// </summary>
        /// <param name="author">The name of the commenting author</param>
        /// <param name="initials">The initials of the commenting author</param>
        /// <param name="comment">The comment text</param>
        [PowerForge.Fluent.FluentScope]
        public WordComment AddComment(string author, string initials, string comment) {
            WordComment wordComment = WordComment.Create(_document, author, initials, comment);

            OfficeXmlNode paragraph = ParagraphNode;
            OfficeXmlNode first = paragraph.FirstChild;
            if (first.Is(W, "pPr")) first = first.NextSibling;
            OfficeXmlNode marker = paragraph.CreateElement(W, "commentRangeStart");
            marker.SetAttribute(W, "id", wordComment.Id);
            paragraph.InsertBefore(marker, first);
            OfficeXmlNode end = InsertBeforeTerminalExtension(paragraph, paragraph.CreateElement(W, "commentRangeEnd"));
            end.SetAttribute(W, "id", wordComment.Id);
            OfficeXmlNode run = InsertBeforeTerminalExtension(paragraph, paragraph.CreateElement(W, "r"));
            run.Append(run.CreateElement(W, "commentReference")).SetAttribute(W, "id", wordComment.Id);
            MarkInlineEdit(paragraph);
            return wordComment;
        }

        // Does this return the paragraph after the line, or does this return the paragraph containing the line?
        /// <summary>
        /// Add horizontal line (sometimes known as horizontal rule) to document proceeding from the paragraph that this is called on.
        /// </summary>
        /// <param name="lineType">The type of the line.</param>
        /// <param name="color">The color of the line</param>
        /// <param name="size">The size of the line.</param>
        /// <param name="space">The space the line takes up.</param>
        /// <returns>The new Paragraph after the line.</returns>
        public WordParagraph AddHorizontalLine(WordBorderStyle? lineType = null, OfficeIMO.OfficeColor? color = null, uint size = 12, uint space = 1) {
            lineType ??= WordBorderStyle.Single;
            OfficeXmlNode paragraphProperties = EditParagraphProperties();
            paragraphProperties.RemoveChildren(W, "pBdr");
            OfficeXmlNode borders = paragraphProperties.AddOrdered(W, "pBdr", WPPrView.Order);
            OfficeXmlNode bottom = borders.Append(borders.CreateElement(W, "bottom"));
            bottom.SetAttribute(W, "val", lineType.Value.ToOpenXmlToken());
            bottom.SetAttribute(W, "color", color != null ? color.Value.ToRgbHex() : "auto");
            bottom.SetAttribute(W, "sz", size.ToString(System.Globalization.CultureInfo.InvariantCulture));
            bottom.SetAttribute(W, "space", space.ToString(System.Globalization.CultureInfo.InvariantCulture));
            return this;
        }

        /// <summary>
        /// Add bookmark to a word document proceeding from the paragraph this was called on.
        /// </summary>
        /// <param name="bookmarkName">The name of the bookmark.</param>
        /// <returns>The created object.</returns>
        [PowerForge.Fluent.FluentScope]
        public WordBookmark AddBookmark(string bookmarkName) {
            var bookmark = WordBookmark.AddBookmark(this, bookmarkName);
            return bookmark;
        }

        /// <summary>
        /// Adds a cross reference field to the paragraph.
        /// </summary>
        /// <param name="referenceId">Bookmark or heading identifier.</param>
        /// <param name="type">Type of reference.</param>
        /// <returns>The created object.</returns>
        public WordField AddCrossReference(string referenceId, WordCrossReferenceType type) {
            return WordCrossReference.AddCrossReference(this, referenceId, type);
        }

        /// <summary>
        /// Adds a citation field referencing the specified source tag.
        /// </summary>
        /// <param name="sourceTag">Tag of the bibliographic source.</param>
        /// <returns>The created object.</returns>
        public WordField AddCitation(string sourceTag) {
            var field = new WordCitationField { SourceTag = sourceTag };
            return WordField.AddField(this, field, null!, null!, false);
        }

        /// <summary>
        /// Add fields to a word document proceeding from the paragraph this is called on.
        /// </summary>
        /// <param name="wordFieldType">The type of field to add.</param>
        /// <param name="wordFieldFormat">The format of the field to add.</param>
        /// <param name="customFormat">Custom format string for date or time fields.</param>
        /// <param name="advanced">Use advanced field representation.</param>
        /// <param name="parameters">Usages like <code>parameters = new List&lt; String&gt;{ @"\d 'Default'", @"\c" };</code><br/>
        /// Also see available List of switches per field code:
        /// <see>https://support.microsoft.com/en-us/office/list-of-field-codes-in-word-1ad6d91a-55a7-4a8d-b535-cf7888659a51 </see></param>
        /// <returns>The created object.</returns>
        [PowerForge.Fluent.FluentScope]
        public WordField AddField(WordFieldType wordFieldType, WordFieldFormat? wordFieldFormat = null, string? customFormat = null, bool advanced = false, List<string>? parameters = null) {
            return WordField.AddField(this, wordFieldType, wordFieldFormat, customFormat!, advanced, parameters!);
        }

        /// <summary>
        /// Adds a legacy form field at the end of the paragraph, inside a bookmark with the field's name as Word does.
        /// Set its default text, entries or check box state on the returned field.
        /// </summary>
        /// <param name="type">Kind of form field.</param>
        /// <param name="name">Field name, up to 20 characters.</param>
        /// <returns>The created form field.</returns>
        public WordFormField AddFormField(WordFormFieldType type, string name) => WordFormField.Add(this, type, name);

        /// <summary>
        /// Add a field represented by a <see cref="WordFieldCode"/>.
        /// </summary>
        /// <param name="fieldCode">Field code instance describing instructions and switches.</param>
        /// <param name="wordFieldFormat">Optional field format.</param>
        /// <param name="customFormat">Custom format string for date or time fields.</param>
        /// <param name="advanced">Use advanced field representation.</param>
        /// <returns>The created object.</returns>
        [PowerForge.Fluent.FluentScope]
        public WordField AddField(WordFieldCode fieldCode, WordFieldFormat? wordFieldFormat = null, string? customFormat = null, bool advanced = false) {
            return WordField.AddField(this, fieldCode, wordFieldFormat, customFormat!, advanced);
        }

        /// <summary>
        /// Adds a field constructed using <see cref="WordFieldBuilder"/>.
        /// </summary>
        /// <param name="builder">Field builder instance.</param>
        /// <param name="advanced">Use advanced field representation.</param>
        /// <returns>The created object.</returns>
        [PowerForge.Fluent.FluentScope]
        public WordField AddField(WordFieldBuilder builder, bool advanced = false) {
            return WordField.AddField(this, builder, advanced);
        }

        /// <summary>
        /// Adds a page number field to the paragraph.
        /// </summary>
        /// <remarks>The generated fields and separator copy this run's formatting and follow later font-family, font-size and color changes to this run while authoring. Unrelated runs retain their own formatting. Saved fields contain explicit run properties.</remarks>
        /// <param name="includeTotalPages">If true adds a NUMPAGES field preceded by text " of ".</param>
        /// <param name="format">Optional field format to apply.</param>
        /// <param name="separator">Text inserted between the current page and total pages fields.</param>
        /// <returns>The paragraph that this was called on.</returns>
        [PowerForge.Fluent.FluentScope]
        public WordParagraph AddPageNumber(bool includeTotalPages = false, WordFieldFormat? format = null, string separator = " of ") {
            OfficeXmlNode source = EditPageNumberSourceRun();
            OfficeXmlNode previous = ParagraphNode.LastChild;
            this.AddField(WordFieldType.Page, format);
            if (includeTotalPages) {
                this.AddText(separator);
                this.AddField(WordFieldType.NumPages, format);
            }
            InheritPageNumberFormatting(source, previous);
            return this;
        }

        /// <summary>
        /// Adds a mathematical equation represented as OMML XML.
        /// </summary>
        /// <param name="omml">Office Math Markup Language (OMML) fragment.</param>
        /// <returns>The created object.</returns>
        [PowerForge.Fluent.FluentScope]
        public WordEquation AddEquation(string omml) {
            if (string.IsNullOrWhiteSpace(omml)) {
                throw new ArgumentNullException(nameof(omml));
            }

            OfficeXmlNode math = WordMathMarkup.ParseAuthoredEquation(omml);
            OfficeXmlNode paragraph = EditParagraphForField();
            OfficeXmlNode inserted = InsertBeforeTerminalExtension(paragraph, math);
            MarkInlineEdit(inserted);
            return WrapInlineEquation(paragraph, inserted);
        }

        /// <summary>
        /// Add hyperlink with URL to a word document proceding from the paragraph that this was called on.
        /// </summary>
        /// <param name="text">The text to insert as the URL.</param>
        /// <param name="uri">The uri that this points to.</param>
        /// <param name="addStyle">The optional style of the link.</param>
        /// <param name="tooltip">The optional tooltip to display over the link.</param>
        /// <param name="history"></param>
        /// <returns>The created object.</returns>
        [PowerForge.Fluent.FluentScope]
#pragma warning disable RS0026, RS0027 // Existing overload family renamed for 4.0; the overloads take different argument types.
        public WordHyperlink AddHyperlink(string text, Uri uri, bool addStyle = false, string tooltip = "", bool history = true) {
#pragma warning restore RS0026, RS0027
            var hyperlink = WordHyperlink.AddHyperlink(this, text, uri, addStyle, tooltip, history);
            return hyperlink;
        }

        /// <summary>
        /// Add hyperlink with an anchor to a word document proceding from the paragraph that this was called on.
        /// </summary>
        /// <param name="text">The text to insert as the URL.</param>
        /// <param name="anchor">The anchor to point at.</param>
        /// <param name="addStyle">The optional style of this link.</param>
        /// <param name="tooltip">The optional tooltip over this link.</param>
        /// <param name="history"></param>
        /// <returns>The created object.</returns>
        [PowerForge.Fluent.FluentScope]
#pragma warning disable RS0026, RS0027 // Existing overload family renamed for 4.0; the overloads take different argument types.
        public WordHyperlink AddHyperlink(string text, string anchor, bool addStyle = false, string tooltip = "", bool history = true) {
#pragma warning restore RS0026, RS0027
            var hyperlink = WordHyperlink.AddHyperlink(this, text, anchor, addStyle, tooltip, history);
            return hyperlink;
        }

        /// <summary>
        /// Removes hyperlink from this paragraph and detaches its relationship.
        /// </summary>
        /// <param name="includingParagraph">If true removes the paragraph when it becomes empty.</param>
        public void RemoveHyperlink(bool includingParagraph = false) {
            Hyperlink?.Remove(includingParagraph);
            SetInlineHyperlink(default);
        }
    }
}
