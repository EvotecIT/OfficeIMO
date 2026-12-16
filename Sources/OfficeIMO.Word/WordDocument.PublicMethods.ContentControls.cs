using System.Net.Http;

namespace OfficeIMO.Word {
    public partial class WordDocument {
        /// <summary>Gets generic text content controls without the SDT wrappers belonging to native check boxes, dates, choices, pictures or repeating sections.</summary>
        /// <remarks>The six specialized collections retain their native output types. Values are live control wrappers in a detached collection.</remarks>
        public IReadOnlyList<WordStructuredDocumentTag> TextContentControls {
            get {
                var specialized = GetSpecializedStructuredDocumentTagElements();
                return StructuredDocumentTags.Where(control => !IsSpecializedStructuredDocumentTag(control, specialized)).ToArray();
            }
        }

        /// <summary>
        /// Adds a new paragraph with a content control (structured document tag).
        /// </summary>
        /// <param name="text">Initial text of the control.</param>
        /// <param name="alias">Optional alias for the control.</param>
        /// <param name="tag">Optional tag for the control.</param>
        /// <returns>The created <see cref="WordStructuredDocumentTag"/>.</returns>
        public WordStructuredDocumentTag AddStructuredDocumentTag(string text, string? alias = null, string? tag = null) {
            return this.AddParagraph().AddStructuredDocumentTag(text, alias!, tag!);
        }

        /// <summary>
        /// Adds a new paragraph with a repeating section content control.
        /// </summary>
        /// <param name="sectionTitle">Optional title of the repeating section.</param>
        /// <param name="alias">Optional alias for the control.</param>
        /// <param name="tag">Optional tag for the control.</param>
        /// <returns>The created <see cref="WordRepeatingSection"/>.</returns>
        public WordRepeatingSection AddRepeatingSection(string? sectionTitle = null, string? alias = null, string? tag = null) {
            return this.AddParagraph().AddRepeatingSection(sectionTitle!, alias!, tag!);
        }

        /// <summary>
        /// Embeds another document as an alternative format part.
        /// </summary>
        /// <param name="fileName">Path to the document.</param>
        /// <param name="type">Optional format part type.</param>
        /// <returns>The created <see cref="WordEmbeddedDocument"/>.</returns>
        public WordEmbeddedDocument AddEmbeddedDocument(string fileName, WordAlternativeFormatImportPartType? type = null) {
            return new WordEmbeddedDocument(this, fileName, type, false);
        }

        /// <summary>
        /// Embeds HTML content as an alternative format part.
        /// </summary>
        /// <param name="htmlContent">HTML content to embed.</param>
        /// <param name="type">Format part type.</param>
        /// <returns>The created <see cref="WordEmbeddedDocument"/>.</returns>
        public WordEmbeddedDocument AddEmbeddedFragment(string htmlContent, WordAlternativeFormatImportPartType type) {
            return new WordEmbeddedDocument(this, htmlContent, type, true);
        }

        /// <summary>
        /// Finds the first content control of type <typeparamref name="T"/> whose tag or alias matches.
        /// </summary>
        /// <typeparam name="T">
        /// <see cref="WordStructuredDocumentTag"/>, <see cref="WordCheckBox"/>, <see cref="WordDatePicker"/>,
        /// <see cref="WordDropDownList"/>, <see cref="WordComboBox"/>, <see cref="WordPictureControl"/> or
        /// <see cref="WordRepeatingSection"/>.
        /// </typeparam>
        /// <param name="tagOrAlias">Tag or alias to look for.</param>
        /// <param name="key">Which identifier to compare, and in which order. Defaults to the tag, then the alias.</param>
        /// <returns>The matching control or <c>null</c>.</returns>
        public T? GetContentControl<T>(string tagOrAlias, WordContentControlFormKey key = WordContentControlFormKey.TagThenAlias) where T : class {
            ArgumentNullException.ThrowIfNull(tagOrAlias);
            var candidates = ContentControlCandidates(typeof(T)).ToArray();
            bool byTag = key != WordContentControlFormKey.Alias;
            bool byAlias = key != WordContentControlFormKey.Tag;
            bool aliasFirst = key == WordContentControlFormKey.Alias || key == WordContentControlFormKey.AliasThenTag;
            object? match = null;
            if (!aliasFirst && byTag) match = candidates.FirstOrDefault(candidate => candidate.Tag == tagOrAlias).Control;
            if (match == null && byAlias) match = candidates.FirstOrDefault(candidate => candidate.Alias == tagOrAlias).Control;
            if (match == null && aliasFirst && byTag) match = candidates.FirstOrDefault(candidate => candidate.Tag == tagOrAlias).Control;
            return (T?)match;
        }

        private IEnumerable<(object? Control, string? Tag, string? Alias)> ContentControlCandidates(Type type) {
            if (type == typeof(WordStructuredDocumentTag)) return StructuredDocumentTags.Select(control => ((object?)control, control.Tag, control.Alias));
            if (type == typeof(WordCheckBox)) return CheckBoxes.Select(control => ((object?)control, control.Tag, control.Alias));
            if (type == typeof(WordDatePicker)) return DatePickers.Select(control => ((object?)control, control.Tag, control.Alias));
            if (type == typeof(WordDropDownList)) return DropDownLists.Select(control => ((object?)control, control.Tag, control.Alias));
            if (type == typeof(WordComboBox)) return ComboBoxes.Select(control => ((object?)control, control.Tag, control.Alias));
            if (type == typeof(WordPictureControl)) return PictureControls.Select(control => ((object?)control, control.Tag, control.Alias));
            if (type == typeof(WordRepeatingSection)) return RepeatingSections.Select(control => ((object?)control, control.Tag, control.Alias));
            throw new NotSupportedException(type.Name + " is not a Word content control type.");
        }

        /// <summary>
        /// Removes an embedded document from the document.
        /// </summary>
        /// <param name="embeddedDocument">Embedded document to remove.</param>
        public void RemoveEmbeddedDocument(WordEmbeddedDocument embeddedDocument) {
            ArgumentNullException.ThrowIfNull(embeddedDocument);

            embeddedDocument.Remove();
        }
    }
}
