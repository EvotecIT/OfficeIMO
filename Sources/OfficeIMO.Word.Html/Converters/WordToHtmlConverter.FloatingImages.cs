using AngleSharp.Dom;
using System.Globalization;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word.Html {
    internal partial class WordToHtmlConverter {
        private const double EmusPerPixel = 9525D;

        /// <summary>
        /// Lays out a floating Word picture the way its wrapping reads in a reflowed page: square, tight and
        /// through wrapping float to the side the picture sits on, with Word's wrap distances as margins, and
        /// top-and-bottom wrapping puts the picture on its own line. Pictures behind or in front of the text
        /// stay in the text flow.
        /// </summary>
        private static void ApplyFloatingImageLayout(IDocument owner, IElement element, WordImage image, WordDocument document) {
            OfficeXmlNode anchor = image.ImageDrawingNode.Child(WordXml.Wp, "anchor");
            if (anchor.IsNone) return;

            WordImageTextWrapping? wrap;
            try {
                wrap = image.WrapText;
            } catch (InvalidOperationException) {
                return;
            }

            List<string>? styles = GetFloatingLayoutStyles(anchor, wrap, image.Width?.ToEmus() ?? 0D, image.OccurrenceNode, document);
            if (styles == null) return;

            // Inline SVG markup is parsed into its own document, so the output document is passed explicitly.
            string? ownStyle = element.GetAttribute("style");
            string layout = string.Join(";", styles);
            SetOutputAttribute(owner, element, "style",
                string.IsNullOrWhiteSpace(ownStyle) ? layout : ownStyle!.TrimEnd(' ', ';') + ";" + layout, "Image:float");
        }

        /// <summary>
        /// The CSS for an anchored drawing of the given width: square, tight and through wrapping float to the side
        /// the drawing sits on, with Word's wrap distances as margins, and top-and-bottom wrapping puts it on its
        /// own line. Null for wrapping that leaves the drawing in the text flow (behind or in front of the text).
        /// </summary>
        private static List<string>? GetFloatingLayoutStyles(
            OfficeXmlNode anchor,
            WordImageTextWrapping? wrap,
            double widthEmus,
            OfficeXmlNode occurrence,
            WordDocument document) {
            var styles = new List<string>();
            // A distance on the square, tight or through wrap element overrides the anchor's.
            OfficeXmlNode wrapElement = GetSideWrapElement(anchor);
            string top = FormatEmusAsPixels(Distance("distT"));
            string bottom = FormatEmusAsPixels(Distance("distB"));
            switch (wrap) {
                case WordImageTextWrapping.Square:
                case WordImageTextWrapping.Tight:
                case WordImageTextWrapping.Through:
                    string? side = GetFloatSide(anchor, wrapElement, widthEmus, occurrence, document);
                    if (side == null) {
                        AddBlockLayout(styles, "center", top, bottom);
                        break;
                    }
                    styles.Add("float:" + side);
                    // The text runs past the side away from the page edge, so only that side keeps its distance.
                    string facing = FormatEmusAsPixels(Distance(side == "left" ? "distR" : "distL"));
                    styles.Add(side == "left"
                        ? $"margin:{top} {facing} {bottom} 0"
                        : $"margin:{top} 0 {bottom} {facing}");
                    break;
                case WordImageTextWrapping.TopAndBottom:
                    AddBlockLayout(styles, GetHorizontalAlignment(anchor), top, bottom);
                    break;
                default:
                    return null;
            }
            return styles;

            long? Distance(string name) => wrapElement.Int64Attribute(name) ?? anchor.Int64Attribute(name);
        }

        private static OfficeXmlNode GetSideWrapElement(OfficeXmlNode anchor) {
            OfficeXmlNode wrapElement = anchor.Child(WordXml.Wp, "wrapSquare");
            if (wrapElement.IsNone) wrapElement = anchor.Child(WordXml.Wp, "wrapTight");
            if (wrapElement.IsNone) wrapElement = anchor.Child(WordXml.Wp, "wrapThrough");
            return wrapElement;
        }

        private static void AddBlockLayout(List<string> styles, string? alignment, string top, string bottom) {
            styles.Add("display:block");
            styles.Add(alignment switch {
                "center" => $"margin:{top} auto {bottom}",
                "right" or "outside" => $"margin:{top} 0 {bottom} auto",
                _ => $"margin:{top} 0 {bottom}",
            });
        }

        // Word wraps text on both sides of a picture centred between them, which CSS cannot draw, so a
        // centred picture gets a line of its own (null).
        private static string? GetFloatSide(OfficeXmlNode anchor, OfficeXmlNode wrapElement, double widthEmus, OfficeXmlNode occurrence, WordDocument document) {
            switch (wrapElement.Attribute("wrapText")) {
                case "left":
                    return "right";
                case "right":
                    return "left";
            }

            switch (GetHorizontalAlignment(anchor)) {
                case "left":
                case "inside":
                    return "left";
                case "right":
                case "outside":
                    return "right";
                case "center":
                    return null;
            }

            return IsRightOfCentre(anchor, widthEmus, occurrence, document) ? "right" : "left";
        }

        private static string? GetHorizontalAlignment(OfficeXmlNode anchor) {
            OfficeXmlNode alignment = anchor.Child(WordXml.Wp, "positionH").Child(WordXml.Wp, "align");
            return alignment.IsNone ? null : alignment.InnerText.Trim();
        }

        private static bool IsRightOfCentre(OfficeXmlNode anchor, double widthEmus, OfficeXmlNode occurrence, WordDocument document) {
            OfficeXmlNode position = anchor.Child(WordXml.Wp, "positionH");
            if (!long.TryParse(position.Child(WordXml.Wp, "posOffset").InnerText, NumberStyles.Integer, CultureInfo.InvariantCulture, out long offset)) {
                return false;
            }
            double? referenceWidth = GetHorizontalReferenceWidthEmus(occurrence, document, position.Attribute("relativeFrom"));
            if (referenceWidth is not double width || width <= 0) return false;
            return offset + widthEmus / 2D > width / 2D;
        }

        private static double? GetHorizontalReferenceWidthEmus(OfficeXmlNode occurrence, WordDocument document, string? relativeFrom) {
            OfficeXmlNode paragraph = occurrence.AncestorOrSelf(WordXml.W, "p");
            WordSection? section = paragraph.IsNone ? null : WordParagraph.Wrap(document, paragraph).GetBodySection();
            section ??= document.Sections.FirstOrDefault();
            if (section?.PageSetup.Size.Width is not OfficeLength pageWidth) return null;
            if (relativeFrom == "page") return pageWidth.ToEmus();
            double left = section.PageSetup.Margins.Left?.ToEmus() ?? 0D;
            double right = section.PageSetup.Margins.Right?.ToEmus() ?? 0D;
            double textWidth = pageWidth.ToEmus() - left - right;
            // Headers and footers span the page's text width whatever columns the body below them uses.
            bool inBodyColumns = occurrence.AncestorOrSelf(WordXml.W, "hdr").IsNone && occurrence.AncestorOrSelf(WordXml.W, "ftr").IsNone;
            return relativeFrom == "column" && inBodyColumns ? GetColumnWidthEmus(section, textWidth) : textWidth;
        }

        /// <summary>
        /// The width of one column of a section set in columns, as the HTML lays them out: an equal share of the text
        /// area, since CSS columns share one width and the column a drawing is anchored in is known only after layout.
        /// </summary>
        private static double GetColumnWidthEmus(WordSection section, double textWidth) {
            (int Count, long GapTwips, bool Uneven, bool Separator) columns;
            try {
                columns = ReadSectionColumns(section);
            } catch (Exception exception) when (exception is FormatException or OverflowException or InvalidDataException) {
                return textWidth;
            }
            if (columns.Count < 2) return textWidth;
            double width = GetEqualColumnWidth(textWidth, columns.Count, columns.GapTwips * 635D);
            return width > 0D ? width : textWidth;
        }

        private static string FormatEmusAsPixels(long? emus) {
            if (emus is not long value || value <= 0) return "0";
            return (value / EmusPerPixel).ToString("0.##", CultureInfo.InvariantCulture) + "px";
        }
    }
}
