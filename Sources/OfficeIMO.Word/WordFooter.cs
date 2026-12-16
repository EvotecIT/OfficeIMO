
namespace OfficeIMO.Word {
    /// <summary>
    /// Provides access to the footer instances associated with a
    /// <see cref="WordDocument"/> section.
    /// </summary>
    internal sealed class WordFooters {
        /// <summary>
        /// Gets or sets the default footer for the section.
        /// </summary>
        public WordFooter? Default {
            get;
            set;
        }

        /// <summary>
        /// Gets or sets the footer used for even pages.
        /// </summary>
        public WordFooter? Even {
            get;
            set;
        }

        /// <summary>
        /// Gets or sets the footer used for the first page.
        /// </summary>
        public WordFooter? First {
            get;
            set;
        }
    }
    /// <summary>
    /// Represents a footer in a Word document and allows manipulation
    /// of its contents.
    /// </summary>
    [PowerForge.Fluent.Fluent, PowerForge.Fluent.FluentScope]
    public sealed partial class WordFooter : WordHeaderFooter {
        private readonly WordSection _section;

        internal WordFooter(WordDocument document, WordSection section, string? ownedPartName) {
            _document = document;
            _section = section;
            RememberOwnedStory(ownedPartName);
        }

        /// <summary>
        /// Adds a page number to this footer using the specified style.
        /// </summary>
        /// <param name="wordPageNumberStyle">Style of the page number to insert.</param>
        /// <returns>The created <see cref="WordPageNumber"/> instance.</returns>
        [PowerForge.Fluent.FluentScope]
        public WordPageNumber AddPageNumber(WordPageNumberStyle wordPageNumberStyle) {
            var pageNumber = new WordPageNumber(_document, this, wordPageNumberStyle);
            return pageNumber;
        }

        /// <summary>
        /// Removes footers from the specified <see cref="WordDocument"/>.
        /// When no <paramref name="types"/> are provided all footers are removed.
        /// </summary>
        /// <param name="document">Document to operate on.</param>
        /// <param name="types">Footer types to remove.</param>
        public static void RemoveFooters(WordDocument document, params OfficeHeaderFooterKind[] types) {
            if (!document.TryRemoveOwnedRunningStories(header: false, types)) {
                if (document.IsDisposed) throw new ObjectDisposedException(nameof(WordDocument));
                throw new InvalidOperationException("A read-only document's footers cannot be removed.");
            }
        }
    }
}
