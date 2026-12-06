using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Word {
    /// <summary>Provides operations for a single tab character within a paragraph.</summary>
    public sealed class WordTabChar : WordElement {
        private readonly WordParagraph _owner;
        private readonly OfficeXmlNode _run;
        private readonly OfficeXmlNode _tab;
        private OfficeXmlNode Run => _owner._document.ReadRetainedNode(_run);
        private OfficeXmlNode TabElement => _owner._document.ReadRetainedNode(_tab);

        internal WordTabChar(WordParagraph owner, OfficeXmlNode run, OfficeXmlNode tab) {
            _owner = owner;
            _run = owner._document.TrackRetainedNode(run);
            _tab = tab;
        }

        /// <summary>Removes this tab character from the document and optionally deletes the parent paragraph.</summary>
        /// <param name="includingParagraph">Whether to remove the containing paragraph.</param>
        public void Remove(bool includingParagraph = false) {
            OfficeXmlNode run = Run;
            _owner.MarkInlineEdit(run);
            if (includingParagraph) {
                _owner.ParagraphNode.Remove();
            } else if (!run.FirstChild.IsNone && run.FirstChild == run.LastChild) {
                run.Remove();
            } else {
                TabElement.Remove();
            }
        }
    }
}
