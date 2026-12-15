using System.Reflection;
using System.Xml.Linq;

namespace OfficeIMO.Word {
    // Contains public methods for editing paragraphs.
    public partial class WordParagraph {
        // Should the return type be changed to signify the difference between paragraph and run?
        /// <summary>
        /// Add a text to existing paragraph
        /// </summary>
        /// <param name="text">The text to be added to the paragraph.</param>
        /// <returns>The paragraph containing the new text.</returns>
        [PowerForge.Fluent.FluentScope]
        public WordParagraph AddText(string? text) {
            if (_ownedTree != null && TryAddOwnedText(text ?? string.Empty) is { } ownedRun) return ownedRun;
            throw new ObjectDisposedException(nameof(WordDocument));
        }

        /// <summary>
        /// Adds formatted text to the paragraph and applies basic run properties.
        /// </summary>
        /// <param name="text">Text to insert.</param>
        /// <param name="bold">Whether the text should be bold.</param>
        /// <param name="italic">Whether the text should be italic.</param>
        /// <param name="underline">Optional underline style.</param>
        /// <returns>The run containing the formatted text.</returns>
        public WordParagraph AddFormattedText(string text, bool bold = false, bool italic = false, OfficeTextDecorationStyle? underline = null) {
            var run = AddText(text);
            if (bold) {
                run.SetBold();
            }
            if (italic) {
                run.SetItalic();
            }
            if (underline != null) {
                run.UnderlineStyle = underline.Value;
            }
            return run;
        }
    }
}
