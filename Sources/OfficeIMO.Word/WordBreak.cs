using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Word {
    /// <summary>Represents a page, column or text-wrapping break.</summary>
    public sealed class WordBreak : WordElement {
        private const int W = OfficeXmlNamespaces.WordprocessingML;
        private readonly WordParagraph _owner;
        private readonly OfficeXmlNode _run;
        private readonly OfficeXmlNode _break;
        private OfficeXmlNode Run => _owner._document?.ReadRetainedNode(_run) ?? _run;
        private OfficeXmlNode BreakElement => _owner._document?.ReadRetainedNode(_break) ?? _break;

        /// <summary>The paragraph that holds the break.</summary>
        internal WordParagraph Paragraph => _owner;

        internal WordBreak(WordParagraph owner, OfficeXmlNode run, OfficeXmlNode selectedBreak) {
            _owner = owner;
            _run = owner._document?.TrackRetainedNode(run) ?? run;
            _break = selectedBreak;
        }

        /// <summary>Gets the explicitly authored break type.</summary>
        public WordBreakType? BreakType => BreakElement.Attribute(W, "type") switch {
            null => null,
            "page" => WordBreakType.Page,
            "column" => WordBreakType.Column,
            "textWrapping" => WordBreakType.TextWrapping,
            string token => throw new FormatException($"Invalid Word break type '{token}'.")
        };

        internal static string TokenFor(WordBreakType breakType) => breakType switch {
            WordBreakType.Page => "page",
            WordBreakType.Column => "column",
            WordBreakType.TextWrapping => "textWrapping",
            _ => throw new ArgumentOutOfRangeException(nameof(breakType))
        };

        /// <summary>Removes the break and, when requested, the containing paragraph.</summary>
        /// <param name="includingParagraph">Whether to remove the containing paragraph.</param>
        public void Remove(bool includingParagraph = false) {
            OfficeXmlNode run = Run;
            _owner.MarkInlineEdit(run);
            OfficeXmlNode paragraph = _owner.ParagraphNode;
            if (includingParagraph) {
                paragraph.Remove();
            } else if (!run.FirstChild.IsNone && run.FirstChild == run.LastChild) {
                run.Remove();
                if (paragraph.Child(W, "r").IsNone && paragraph.Child(W, "hyperlink").IsNone &&
                    paragraph.FirstChild == paragraph.LastChild)
                    paragraph.Remove();
            } else {
                BreakElement.Remove();
            }
        }
    }
}
