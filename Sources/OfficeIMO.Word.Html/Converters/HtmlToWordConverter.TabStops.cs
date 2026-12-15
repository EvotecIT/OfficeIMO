using System.Globalization;
using AngleSharp.Dom;

namespace OfficeIMO.Word.Html {
    internal partial class HtmlToWordConverter {
        /// <summary>
        /// Gives the paragraph the tab stop that a Word to HTML export recorded on the box ending at it,
        /// unless the paragraph already has a stop at that position.
        /// </summary>
        private static void AddExportedTabStop(WordParagraph paragraph, IElement box) {
            if (!int.TryParse(box.GetAttribute(HtmlWordRoundTripMarkers.TabPositionAttribute), NumberStyles.Integer,
                    CultureInfo.InvariantCulture, out int position)) {
                return;
            }
            OfficeLength length = OfficeLength.Emus(position * 635L);
            if (paragraph.TabStops.Any(_ => _.Position == length)) return;

            WordTabAlignment? alignment = WordOpenXmlValueTypeExtensions.TryParseOpenXmlValue(
                box.GetAttribute(HtmlWordRoundTripMarkers.TabAlignmentAttribute) ?? string.Empty, out WordTabAlignment parsedAlignment)
                ? parsedAlignment
                : null;
            WordTabLeader? leader = WordOpenXmlValueTypeExtensions.TryParseOpenXmlValue(
                box.GetAttribute(HtmlWordRoundTripMarkers.TabLeaderAttribute) ?? string.Empty, out WordTabLeader parsedLeader)
                ? parsedLeader
                : null;
            paragraph.AddTabStop(length, alignment, leader);
        }
    }
}
