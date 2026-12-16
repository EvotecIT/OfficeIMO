using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word {
    // Provides functionality for creating, loading and manipulating Word documents.
    public partial class WordDocument : IDisposable {

        internal int BookmarkId => GetNextBookmarkId();

        /// <summary>
        /// Gets the table of contents defined in the document.
        /// </summary>
        public WordTableOfContents? TableOfContents => WordTableOfContents.FindFirstTable(this);

        /// <summary>
        /// Gets the cover page if one is defined in the document.
        /// </summary>
        public WordCoverPage? CoverPage {
            get {
                OfficeXmlNode cover = WordInlineCollections.Body(this).ModelChildren("sdt").FirstOrDefault(WordCoverPage.IsCoverPageControl);
                return cover.Exists ? new WordCoverPage(this, cover) : null;
            }
        }
    }
}
