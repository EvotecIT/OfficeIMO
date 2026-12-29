using OfficeIMO.PowerPoint.Legacy;
using OfficeIMO.PowerPoint.OpenXml;
using static OfficeIMO.PowerPoint.LegacyPpt.Internal.LegacyPptXml;
using static OfficeIMO.PowerPoint.LegacyPpt.Write.LegacyPptWriterXml;

namespace OfficeIMO.PowerPoint.LegacyPpt.Write {
    internal static partial class LegacyPptWriter {
        private static LegacyPptWriterTextBoxContent BuildTableCellContentOmittingLoss(OfficeXmlNode tableElement, PowerPointTable table,
            TableGridCell cell, LegacyPptWriterFontCatalog fonts, LegacyPptWriterPictureBulletCatalog pictureBullets) =>
            TryBuildTableCellContentOmittingLoss(tableElement, table, cell, fonts, pictureBullets,
                out LegacyPptWriterTextBoxContent? content, out string? reason) ? content! : throw new NotSupportedException(reason);

        /// <summary>Builds the text of a table cell, simplified when the format can't hold it and the save accepts that.</summary>
        private static bool TryBuildTableCellContentOmittingLoss(OfficeXmlNode tableElement, PowerPointTable table,
            TableGridCell cell, LegacyPptWriterFontCatalog fonts, LegacyPptWriterPictureBulletCatalog pictureBullets,
            out LegacyPptWriterTextBoxContent? content, out string? reason) {
            if (TryBuildTableCellContent(tableElement, table, cell, fonts, pictureBullets, out content, out reason)) return true;
            if (!OmitsLoss) return false;
            OfficeXmlNode simplified = CopyTableCell(tableElement, table, cell, ref pictureBullets);
            OfficeXmlNode body = simplified.Child(A, "txBody");
            SimplifyParagraphs(body.Children(A, "p").ToList(), textBox: null, fonts,
                color => PowerPointSlideImageRenderer.ResolveTableColorForBinary(table, color));
            return TryBuildTableCellContent(simplified, fonts, pictureBullets, out content, out reason);
        }

        private static bool TryBuildTableCellContent(OfficeXmlNode tableElement, PowerPointTable table, TableGridCell cell,
            LegacyPptWriterFontCatalog fonts, LegacyPptWriterPictureBulletCatalog pictureBullets,
            out LegacyPptWriterTextBoxContent? content, out string? reason) {
            OfficeXmlNode source = TableCellForWrite(tableElement, cell.Row, cell.Column);
            // What the cell says itself decides whether the format can hold it; the table style only adds to that.
            if (!TryBuildTableCellContent(source, fonts, pictureBullets, out content, out reason)) return false;
            OfficeXmlNode defaults = TableStyleTextDefaults(table, cell, source);
            if (defaults.IsNone) return true;
            OfficeXmlNode copy = Copy(source);
            pictureBullets = pictureBullets.WithCopy(source, copy);
            foreach (OfficeXmlNode paragraph in copy.Child(A, "txBody").Children(A, "p").ToList()) AddRunDefaults(paragraph, defaults);
            return TryBuildTableCellContent(copy, fonts, pictureBullets, out content, out reason);
        }

        /// <summary>A copy of the cell whose text states what its list style and its table style say about it.</summary>
        private static OfficeXmlNode CopyTableCell(OfficeXmlNode tableElement, PowerPointTable table, TableGridCell cell,
            ref LegacyPptWriterPictureBulletCatalog pictureBullets) {
            OfficeXmlNode source = TableCellForWrite(tableElement, cell.Row, cell.Column);
            OfficeXmlNode copy = Copy(source);
            pictureBullets = pictureBullets.WithCopy(source, copy);
            OfficeXmlNode body = copy.GetOrPrependChild(A, "txBody");
            OfficeXmlNode listStyle = body.Child(A, "lstStyle");
            foreach (OfficeXmlNode child in body.Children().ToList()) {
                if (!child.Is(A, "p") && !child.Is(A, "lstStyle")) child.Remove();
            }
            body.InsertBefore(body.CreateElement(A, "bodyPr"), body.FirstChild);
            if (body.Child(A, "p").IsNone) body.Append(body.CreateElement(A, "p"));
            List<OfficeXmlNode> paragraphs = body.Children(A, "p").ToList();
            AddParagraphMarks(paragraphs);
            foreach (OfficeXmlNode paragraph in paragraphs) MoveListDefaultsToParagraph(paragraph, listStyle, ref pictureBullets);
            if (listStyle.Exists) listStyle.Remove();
            OfficeXmlNode defaults = TableStyleTextDefaults(table, cell, copy);
            if (defaults.Exists) {
                foreach (OfficeXmlNode paragraph in paragraphs) AddRunDefaults(paragraph, defaults);
            }
            return copy;
        }

        /// <summary>
        /// Run properties with the text color and emphasis the table style gives the cell, which the format has no field for,
        /// or none when the style says nothing.
        /// </summary>
        private static OfficeXmlNode TableStyleTextDefaults(PowerPointTable table, TableGridCell cell, OfficeXmlNode context) {
            OfficeXmlNode defaults = context.CreateElement(A, "defRPr");
            foreach (OfficeXmlNode style in PowerPointSlideImageRenderer.ResolveTableCellTextStyleElements(table, cell.Row, cell.Column)) {
                foreach (string name in new[] { "b", "i" }) {
                    if (defaults.Attribute(name) == null && style.Attribute(name) is "on" or "off") {
                        defaults.SetAttribute(name, style.Attribute(name) == "on" ? "1" : "0");
                    }
                }
                if (defaults.Child(A, "solidFill").IsNone && PowerPointSlideImageRenderer.ResolveTableStyleTextColorForBinary(table, style) is { } color) {
                    AppendRgbFill(defaults, OfficeColor.FromRgb(color.R, color.G, color.B));
                }
            }
            return defaults.FirstChild.Exists || defaults.Attribute("b") != null || defaults.Attribute("i") != null ? defaults : default;
        }

        private static void AddRunDefaults(OfficeXmlNode paragraph, OfficeXmlNode defaults) {
            foreach (OfficeXmlNode child in paragraph.Children().ToList()) {
                bool isMark = child.Is(A, "endParaRPr");
                if (!isMark && !child.Is(A, "r") && !child.Is(A, "br") && !child.Is(A, "fld")) continue;
                AddMissingProperties(isMark ? child : child.GetOrPrependChild(A, "rPr"), defaults);
            }
        }
    }
}
