using AngleSharp.Dom;

namespace OfficeIMO.Word.Html {
    internal partial class HtmlToWordConverter {
        /// <summary>
        /// Reads the line an <c>hr</c> draws from its inline border, so a rule exported from a Word
        /// paragraph's bottom border comes back with its style, width and colour. The border is
        /// resolved from its shorthand and longhand declarations with their priority, as for any
        /// other block border. A border without a colour takes the element's text colour, as CSS
        /// draws it.
        /// </summary>
        private bool TryParseHorizontalRuleBorder(
            IElement element,
            out WordBorderStyle style,
            out uint size,
            out OfficeColor color) {
            style = WordBorderStyle.Single;
            size = 0;
            color = OfficeColor.Black;
            string? styleText = element.GetAttribute("style");
            if (string.IsNullOrWhiteSpace(styleText)) {
                return false;
            }

            ParseBlockFrameStyles(
                styleText!,
                inheritedBackground: null,
                new Dictionary<BlockBorderSide, BlockBorderState>(),
                out _,
                out var sideBorders);
            BlockBorder? rule = GetBlockBorder(sideBorders, BlockBorderSide.Top) ?? GetBlockBorder(sideBorders, BlockBorderSide.Bottom);
            if (rule is not { } border || border.Style == WordBorderStyle.None) {
                return false;
            }

            style = border.Style;
            size = border.Size;
            color = border.Color ?? OfficeColor.Parse("#" + ResolveElementTextColor(element));
            return true;
        }
    }
}
