using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word {
    /// <summary>
    /// Manages footnotes within a Word document.
    /// </summary>
    public sealed partial class WordFootnote : WordElement {
        /// <summary>Gets the paragraph handle containing this note's reference run.</summary>
        public WordParagraph Paragraph => _note.Paragraph;

        private readonly WordNoteReference _note;

        private WordFootnote(WordNoteReference note) => _note = note;

        internal WordFootnote(WordDocument document, OfficeXmlNode paragraph, OfficeXmlNode run, OfficeXmlNode reference) {
            _note = new WordNoteReference(document, paragraph, run, "footnote", reference);
        }

        /// <summary>
        /// Gets the paragraphs of the referenced ordinary footnote, or null when its body cannot be resolved.
        /// A note can contain multiple paragraphs with different formatting.
        /// </summary>
        public IReadOnlyList<WordParagraph>? Paragraphs => _note.Paragraphs;

        /// <summary>The note's paragraphs with the ones inside its content controls and tables, for outputs whose notes hold paragraphs only.</summary>
        internal IReadOnlyList<WordParagraph>? ContentParagraphs => _note.ContentParagraphs;

        /// <summary>
        /// Gets visible text for each top-level paragraph of the referenced ordinary footnote,
        /// or null when its body cannot be resolved. Preserves empty paragraphs, whitespace and
        /// tabs, and includes cached field results without field instructions.
        /// </summary>
        public IReadOnlyList<string>? TextParagraphs => _note.TextParagraphs;

        /// <summary>
        /// Parent Paragraph is Paragraph/Run that has Footnote attached to it.
        /// This provides ability to find proper Run that has Footnote
        /// </summary>
        public WordParagraph? ParentParagraph => _note.ParentParagraph;

        /// <summary>
        /// ReferenceID of Footnote
        /// </summary>
        public long? ReferenceId => _note.Id;

        /// <summary>
        /// Removes this footnote and its reference, preserving other content in the reference run.
        /// </summary>
        public void Remove() => _note.Remove();

        internal static WordFootnote AddFootnote(WordDocument document, WordParagraph paragraph, WordParagraph content) =>
            new(WordNoteReference.Add(document, paragraph, "footnote", content));
    }
}
