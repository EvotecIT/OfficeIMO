using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Word.Pdf {

    public static partial class WordPdfConverterExtensions {
        private static bool IsNativeFloatingTablePosition(OfficeXmlNode position) => position.HasAttributes;

        /// <summary>The room beside a frame that text needs before Word 2013 layout. A floating table has no such limit.</summary>
        private const double NativeOlderFrameTextWidth = 72D;

        /// <summary>
        /// Reads the place of a floating table, or of rows that a frame takes out of the text. In every layout such rows stay
        /// together where they do not fit the page below their text.
        /// </summary>
        private static PdfCore.PdfTablePosition CreateNativeTablePosition(OfficeXmlNode position, bool allowOverlap, bool modernLayout, bool framedRows = false) {
            string verticalAnchorToken = position.WAttr("vertAnchor") ?? "margin";
            PdfCore.PdfTableAnchor horizontalAnchor = position.WAttr("horzAnchor") == "page"
                ? PdfCore.PdfTableAnchor.Page : PdfCore.PdfTableAnchor.Margin;
            PdfCore.PdfTableAnchor verticalAnchor = verticalAnchorToken == "page"
                ? PdfCore.PdfTableAnchor.Page : verticalAnchorToken == "margin"
                    ? PdfCore.PdfTableAnchor.Margin : PdfCore.PdfTableAnchor.Flow;
            string? horizontal = position.WAttr("tblpXSpec");
            global::OfficeIMO.OfficeAlignment alignment = horizontal == "center" ? global::OfficeIMO.OfficeAlignment.Center
                : horizontal == "right" || horizontal == "outside"
                    ? global::OfficeIMO.OfficeAlignment.Right : global::OfficeIMO.OfficeAlignment.Left;
            string? vertical = position.WAttr("tblpYSpec");
            bool relativeVertical = vertical != null && verticalAnchor != PdfCore.PdfTableAnchor.Flow;
            // A table that follows the text has nothing to align with. Word stores the alignments as small negative distances
            // and takes them as such: 4 twips above the text for the top, 8 for the center and so on.
            int flowOffset = vertical switch { "top" => -4, "center" => -8, "bottom" => -12, "inside" => -16, "outside" => -20,
                _ => position.WInt32("tblpY") ?? 0 };
            if (!relativeVertical) vertical = null;
            PdfCore.PdfTableVerticalAlignment verticalAlignment = vertical == "center"
                ? PdfCore.PdfTableVerticalAlignment.Center : vertical == "bottom"
                    ? PdfCore.PdfTableVerticalAlignment.Bottom : vertical == "inside"
                    ? PdfCore.PdfTableVerticalAlignment.Inside : vertical == "outside"
                        ? PdfCore.PdfTableVerticalAlignment.Outside : PdfCore.PdfTableVerticalAlignment.Top;
            return new PdfCore.PdfTablePosition(horizontalAnchor, verticalAnchor, alignment, verticalAlignment,
                global::OfficeIMO.OfficeLength.Points(horizontal != null ? 0 : (position.WInt32("tblpX") ?? 0) / 20D),
                global::OfficeIMO.OfficeLength.Points(vertical != null ? 0 : flowOffset / 20D),
                global::OfficeIMO.OfficeLength.Points(Math.Max(0, (position.WInt32("leftFromText") ?? 0) / 20D)),
                global::OfficeIMO.OfficeLength.Points(Math.Max(0, (position.WInt32("rightFromText") ?? 0) / 20D)),
                global::OfficeIMO.OfficeLength.Points(Math.Max(0, (position.WInt32("topFromText") ?? 0) / 20D)),
                global::OfficeIMO.OfficeLength.Points(Math.Max(0, (position.WInt32("bottomFromText") ?? 0) / 20D)),
                mirrorHorizontalOnEvenPages: horizontal == "inside" || horizontal == "outside",
                allowOverlap: allowOverlap) {
                UsesWordOutsideEdges = true, SplitsAtTextBottom = modernLayout || framedRows, TakesKeptTextAlong = modernLayout,
                StaysWholeOnPage = framedRows && !modernLayout,
                MinimumTextWidthBeside = framedRows && !modernLayout ? NativeOlderFrameTextWidth : 0D
            };
        }
    }
}
