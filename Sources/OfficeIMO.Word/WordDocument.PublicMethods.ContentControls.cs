using System.Net.Http;
using OfficeIMO.Word.OpenXml;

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
            bool byTag = key != WordContentControlFormKey.Alias;
            bool byAlias = key != WordContentControlFormKey.Tag;
            bool aliasFirst = key == WordContentControlFormKey.Alias || key == WordContentControlFormKey.AliasThenTag;
            object? match = null;
            if (!aliasFirst && byTag) match = ContentControlCandidates(typeof(T), "tag", tagOrAlias).FirstOrDefault(candidate => candidate.Tag == tagOrAlias).Control;
            if (match == null && byAlias) match = ContentControlCandidates(typeof(T), "alias", tagOrAlias).FirstOrDefault(candidate => candidate.Alias == tagOrAlias).Control;
            if (match == null && aliasFirst && byTag) match = ContentControlCandidates(typeof(T), "tag", tagOrAlias).FirstOrDefault(candidate => candidate.Tag == tagOrAlias).Control;
            return (T?)match;
        }

        /// <summary>The controls of a type in the body blocks that hold a control with the tag or alias.</summary>
        private IEnumerable<(object? Control, string? Tag, string? Alias)> ContentControlCandidates(Type type, string attribute, string value) {
            HashSet<OfficeXmlNode>? blocks = value.Length == 0 || WordFieldInventory.BodyNode(this).Tree is not { } tree ? null
                : WordElementIndex.BlocksWithControl(tree, attribute, value);
            if (type == typeof(WordStructuredDocumentTag)) return Find(section => section.GetStructuredControls(blocks), control => control.Tag, control => control.Alias);
            if (type == typeof(WordCheckBox)) return Find(section => section.GetInlineControls(paragraph => paragraph.CheckBox, blocks), control => control.Tag, control => control.Alias);
            if (type == typeof(WordDatePicker)) return Find(section => section.GetInlineControls(paragraph => paragraph.DatePicker, blocks), control => control.Tag, control => control.Alias);
            if (type == typeof(WordDropDownList)) return Find(section => section.GetInlineControls(paragraph => paragraph.DropDownList, blocks), control => control.Tag, control => control.Alias);
            if (type == typeof(WordComboBox)) return Find(section => section.GetInlineControls(paragraph => paragraph.ComboBox, blocks), control => control.Tag, control => control.Alias);
            if (type == typeof(WordPictureControl)) return Find(section => section.GetInlineControls(paragraph => paragraph.PictureControl, blocks), control => control.Tag, control => control.Alias);
            if (type == typeof(WordRepeatingSection)) return Find(section => section.GetInlineControls(paragraph => paragraph.RepeatingSection, blocks), control => control.Tag, control => control.Alias);
            throw new NotSupportedException(type.Name + " is not a Word content control type.");

            List<(object? Control, string? Tag, string? Alias)> Find<TControl>(Func<WordSection, IEnumerable<TControl>> read,
                Func<TControl, string?> tag, Func<TControl, string?> alias) where TControl : class {
                var found = new List<(object? Control, string? Tag, string? Alias)>();
                if (blocks is { Count: 0 }) return found;
                using (UseBodySectionSnapshot()) {
                    foreach (WordSection section in Sections) found.AddRange(read(section).Select(control => ((object?)control, tag(control), alias(control))));
                }
                return found;
            }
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
