using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Word {
    /// <summary>Represents a page, column or text-wrapping break.</summary>
    public class WordBreak : WordElement {
        private const int W = OfficeXmlNamespaces.WordprocessingML;
        private readonly WordParagraph _owner;
        private readonly OfficeXmlNode _run;
        private readonly OfficeXmlNode _break;

        internal WordBreak(WordParagraph owner, OfficeXmlNode run, OfficeXmlNode selectedBreak) {
            _owner = owner;
            _run = run;
            _break = selectedBreak;
        }

        /// <summary>Gets the explicitly authored break type.</summary>
        public WordBreakType? BreakType => _break.Attribute(W, "type") switch {
            null => null,
            "page" => WordBreakType.Page,
            "column" => WordBreakType.Column,
            "textWrapping" => WordBreakType.TextWrapping,
            string token => throw new FormatException($"Invalid Word break type '{token}'.")
        };

        /// <summary>Removes the break and, when requested, the containing paragraph.</summary>
        /// <param name="includingParagraph">Whether to remove the containing paragraph.</param>
        public void Remove(bool includingParagraph = false) {
            _owner.MarkInlineEdit(_run);
            OfficeXmlNode paragraph = _owner.ParagraphNode;
            if (includingParagraph) {
                paragraph.Remove();
            } else if (!_run.FirstChild.IsNone && _run.FirstChild == _run.LastChild) {
                _run.Remove();
                if (paragraph.Child(W, "r").IsNone && paragraph.Child(W, "hyperlink").IsNone &&
                    paragraph.FirstChild == paragraph.LastChild)
                    paragraph.Remove();
            } else {
                _break.Remove();
            }
        }
    }
}
