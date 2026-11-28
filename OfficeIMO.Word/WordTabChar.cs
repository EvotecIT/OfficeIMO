using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Word {
    /// <summary>Provides operations for a single tab character within a paragraph.</summary>
    public class WordTabChar : WordElement {
        private readonly WordParagraph _owner;
        private readonly OfficeXmlNode _run;
        private readonly OfficeXmlNode _tab;

        internal WordTabChar(WordParagraph owner, OfficeXmlNode run, OfficeXmlNode tab) {
            _owner = owner;
            _run = run;
            _tab = tab;
        }

        /// <summary>Removes this tab character from the document and optionally deletes the parent paragraph.</summary>
        /// <param name="includingParagraph">Whether to remove the containing paragraph.</param>
        public void Remove(bool includingParagraph = false) {
            _owner.MarkInlineEdit(_run);
            if (includingParagraph) {
                _owner.ParagraphNode.Remove();
            } else if (!_run.FirstChild.IsNone && _run.FirstChild == _run.LastChild) {
                _run.Remove();
            } else {
                _tab.Remove();
            }
        }
    }
}
