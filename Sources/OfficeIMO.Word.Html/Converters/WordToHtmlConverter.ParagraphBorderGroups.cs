using System.Globalization;
using System.Text;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Word.Html {
    internal partial class WordToHtmlConverter {
        /// <summary>Where a paragraph sits in a run of paragraphs Word draws in one border box.</summary>
        private enum BorderGroupPart {
            None,
            First,
            Middle,
            Last
        }

        private static readonly string[] BorderGroupEdges = ["top", "left", "bottom", "right", "between", "bar"];

        /// <summary>
        /// What two consecutive paragraphs must share for Word to draw them in one border box: the
        /// same direct border on every edge and the same side indents. Null when the paragraph has
        /// no visible top, left, bottom or right border.
        /// </summary>
        private static string? GetParagraphBorderGroupKey(WordParagraph paragraph) {
            var borders = paragraph.Borders;
            if (!IsVisibleBorder(borders.TopStyle) && !IsVisibleBorder(borders.LeftStyle) &&
                !IsVisibleBorder(borders.BottomStyle) && !IsVisibleBorder(borders.RightStyle)) {
                return null;
            }

            var key = new StringBuilder();
            foreach (string side in BorderGroupEdges) {
                var edge = borders.Edge(side);
                key.Append(side).Append('=')
                    .Append(edge.WVal()).Append('|')
                    .Append(edge.WAttr("sz")).Append('|')
                    .Append(edge.WAttr("space")).Append('|')
                    .Append(edge.WAttr("color")).Append('|')
                    .Append(edge.WAttr("themeColor")).Append('|')
                    .Append(edge.WAttr("shadow")).Append('|')
                    .Append(edge.WAttr("frame")).Append(';');
            }
            key.Append(paragraph.IndentationBefore?.ToTwips().ToString(CultureInfo.InvariantCulture)).Append(';')
                .Append(paragraph.IndentationAfter?.ToTwips().ToString(CultureInfo.InvariantCulture));
            return key.ToString();
        }

        private static bool IsVisibleBorder(WordBorderStyle? style) =>
            style is { } value && value != WordBorderStyle.None && value != WordBorderStyle.Nil;
    }
}
