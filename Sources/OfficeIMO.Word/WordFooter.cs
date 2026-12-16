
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

    }
}
