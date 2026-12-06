using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word {

    /// <summary>
    /// Handles endnotes.
    /// </summary>
    public sealed partial class WordEndNote : WordElement {
        /// <summary>Gets the paragraph handle containing this note's reference run.</summary>
        public WordParagraph Paragraph => _note.Paragraph;

        private readonly WordNoteReference _note;

        private WordEndNote(WordNoteReference note) => _note = note;

        internal WordEndNote(WordDocument document, OfficeXmlNode paragraph, OfficeXmlNode run, OfficeXmlNode reference) {
            _note = new WordNoteReference(document, paragraph, run, "endnote", reference);
        }

        /// <summary>
        /// Gets the paragraphs of the referenced ordinary endnote, or null when its body cannot be resolved.
        /// A note can contain multiple paragraphs with different formatting.
        /// </summary>
        public IReadOnlyList<WordParagraph>? Paragraphs => _note.Paragraphs;

        /// <summary>
        /// Gets visible text for each top-level paragraph of the referenced ordinary endnote,
        /// or null when its body cannot be resolved. Preserves empty paragraphs, whitespace and
        /// tabs, and includes cached field results without field instructions.
        /// </summary>
        public IReadOnlyList<string>? TextParagraphs => _note.TextParagraphs;

        /// <summary>
        /// Parent paragraph containing the endnote reference.
        /// </summary>
        public WordParagraph? ParentParagraph => _note.ParentParagraph;

        /// <summary>
        /// Gets the endnote reference identifier if available.
        /// </summary>
        public long? ReferenceId => _note.Id;

        /// <summary>
        /// Removes this endnote and its reference, preserving other content in the reference run.
        /// </summary>
        public void Remove() => _note.Remove();

        internal static WordEndNote AddEndNote(WordDocument document, WordParagraph paragraph, WordParagraph content) =>
            new(WordNoteReference.Add(document, paragraph, "endnote", content));
    }
}
