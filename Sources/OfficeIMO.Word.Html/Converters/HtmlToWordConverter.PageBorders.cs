using System.Globalization;
using AngleSharp.Dom;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Word.Html {
    internal partial class HtmlToWordConverter {
        /// <summary>True for the page-border box an exported Word section draws over its page.</summary>
        private static bool IsExportedPageBorders(IElement element) =>
            element.ClassList.Contains(HtmlWordRoundTripMarkers.PageBorderClass) &&
            element.ParentElement is { } parent &&
            parent.TagName.Equals("section", StringComparison.OrdinalIgnoreCase) &&
            IsExportedWordSectionElement(parent);

        /// <summary>
        /// Restores a section's page borders (<c>w:pgBorders</c>) from the box an exported section draws:
        /// each side's border, its space from the text or page edge, and where that space is measured from.
        /// </summary>
        private const double MaxPageBorderSpacePoints = 31D;

        private void ApplyExportedPageBorders(IElement element, WordSection section) {
            string[] spaces = (element.GetAttribute(HtmlWordRoundTripMarkers.PageBorderSpaceAttribute) ?? string.Empty)
                .Split(new[] { ' ' }, StringSplitOptions.RemoveEmptyEntries);
            // The block-frame cascade resolves each side as a browser does: an important declaration over a normal
            // one, a later one over an earlier one, and width, style and colour longhands over the shorthand.
            ParseBlockFrameStyles(
                element.GetAttribute("style") ?? string.Empty,
                inheritedBackground: null,
                new Dictionary<BlockBorderSide, BlockBorderState>(),
                out _,
                out Dictionary<BlockBorderSide, BlockBorderState> sideBorders);

            WordBorders borders = section.Borders;
            // A side without a colour of its own draws in the text colour, as a CSS border does.
            string textColor = ResolveElementTextColor(element);
            bool any = false;
            BlockBorderSide[] sides = { BlockBorderSide.Top, BlockBorderSide.Right, BlockBorderSide.Bottom, BlockBorderSide.Left };
            for (int index = 0; index < sides.Length; index++) {
                if (GetBlockBorder(sideBorders, sides[index]) is not { } border) {
                    continue;
                }
                WordBorderStyle style = border.Style;
                // Word measures page border space in whole points from 0 to 31; other values keep Word's default.
                OfficeLength? space = index < spaces.Length &&
                    double.TryParse(spaces[index], NumberStyles.Float, CultureInfo.InvariantCulture, out double points) &&
                    points >= 0D && points <= MaxPageBorderSpacePoints
                    ? OfficeLength.Points(points)
                    : null;
                OfficeLength? width = WordBorderLengths.FromSize(border.Size);
                string hex = border.Color?.ToRgbHex() ?? textColor;
                switch (sides[index]) {
                    case BlockBorderSide.Top:
                        borders.TopStyle = style; borders.TopSize = width; borders.TopColorValue = hex; borders.TopSpace = space;
                        break;
                    case BlockBorderSide.Right:
                        borders.RightStyle = style; borders.RightSize = width; borders.RightColorValue = hex; borders.RightSpace = space;
                        break;
                    case BlockBorderSide.Bottom:
                        borders.BottomStyle = style; borders.BottomSize = width; borders.BottomColorValue = hex; borders.BottomSpace = space;
                        break;
                    default:
                        borders.LeftStyle = style; borders.LeftSize = width; borders.LeftColorValue = hex; borders.LeftSpace = space;
                        break;
                }
                any = true;
            }

            if (any && string.Equals(element.GetAttribute(HtmlWordRoundTripMarkers.PageBorderOffsetAttribute), "page", StringComparison.OrdinalIgnoreCase)) {
                WordSection.FindSectionChild(section.EditSectionNode(), "pgBorders").SetAttribute(WordXml.W, "offsetFrom", "page");
            }
        }
    }
}
