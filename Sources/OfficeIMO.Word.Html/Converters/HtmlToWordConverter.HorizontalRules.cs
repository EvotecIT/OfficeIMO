using AngleSharp.Dom;

namespace OfficeIMO.Word.Html {
    internal partial class HtmlToWordConverter {
        /// <summary>
        /// Reads the line an <c>hr</c> draws from its inline border, so a rule exported from a Word
        /// paragraph's bottom border comes back with its style, width and colour.
        /// </summary>
        private static bool TryParseHorizontalRuleBorder(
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

            string? rule = null;
            foreach (var part in styleText!.Split(new[] { ';' }, StringSplitOptions.RemoveEmptyEntries)) {
                var pieces = part.Split(new[] { ':' }, 2);
                if (pieces.Length != 2) {
                    continue;
                }
                string name = pieces[0].Trim().ToLowerInvariant();
                if (name == "border-top" || (name == "border-bottom" && rule == null)) {
                    rule = pieces[1].Trim();
                }
            }

            return rule != null &&
                TryParseBorder(rule, out style, out size, out color) &&
                style != WordBorderStyle.None;
        }
    }
}
