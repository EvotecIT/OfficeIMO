using System.Globalization;
using System.Text;
using System.Xml;
using System.Xml.Linq;
using Color = OfficeIMO.OfficeColor;

namespace OfficeIMO.Visio {
    public partial class VisioDocument {

        private void WriteTextBlockCells(XmlWriter writer, string ns, VisioTextStyle? textStyle, bool includeTextTransform = true, IReadOnlyDictionary<string, XElement>? nativeCells = null) {
            if (textStyle == null) {
                return;
            }

            if (textStyle.LeftMarginInches.HasValue) {
                WriteCell(writer, ns, "LeftMargin", textStyle.LeftMarginInches.Value);
            }

            if (textStyle.RightMarginInches.HasValue) {
                WriteCell(writer, ns, "RightMargin", textStyle.RightMarginInches.Value);
            }

            if (textStyle.TopMarginInches.HasValue) {
                WriteCell(writer, ns, "TopMargin", textStyle.TopMarginInches.Value);
            }

            if (textStyle.BottomMarginInches.HasValue) {
                WriteCell(writer, ns, "BottomMargin", textStyle.BottomMarginInches.Value);
            }

            if (textStyle.VerticalAlignment.HasValue) {
                WriteCell(writer, ns, "VerticalAlign", (int)textStyle.VerticalAlignment.Value);
            }

            WriteTextBackgroundColorCell(writer, ns, textStyle);
            WriteTextBackgroundTransparencyCell(writer, ns, textStyle);

            if (!includeTextTransform) {
                return;
            }

            if (textStyle.TextPinXInches.HasValue) {
                WriteFrameCell(writer, ns, nativeCells, "TxtPinX", textStyle.TextPinXInches.Value);
            }

            if (textStyle.TextPinYInches.HasValue) {
                WriteFrameCell(writer, ns, nativeCells, "TxtPinY", textStyle.TextPinYInches.Value);
            }

            if (textStyle.TextWidthInches.HasValue) {
                WriteFrameCell(writer, ns, nativeCells, "TxtWidth", textStyle.TextWidthInches.Value);
            }

            if (textStyle.TextHeightInches.HasValue) {
                WriteFrameCell(writer, ns, nativeCells, "TxtHeight", textStyle.TextHeightInches.Value);
            }

            if (textStyle.TextLocPinXInches.HasValue) {
                WriteFrameCell(writer, ns, nativeCells, "TxtLocPinX", textStyle.TextLocPinXInches.Value);
            }

            if (textStyle.TextLocPinYInches.HasValue) {
                WriteFrameCell(writer, ns, nativeCells, "TxtLocPinY", textStyle.TextLocPinYInches.Value);
            }

            if (textStyle.TextAngle.HasValue) {
                WriteFrameCell(writer, ns, nativeCells, "TxtAngle", textStyle.TextAngle.Value);
            }
        }

        private static void WriteTextStyleSections(XmlWriter writer, string ns, VisioTextStyle? textStyle,
            VisioTextSectionSource? character = null, VisioTextSectionSource? paragraph = null,
            IEnumerable<XElement>? nativeSections = null) {
            WriteCharSection(writer, ns, textStyle, character, nativeSections);
            WriteParaSection(writer, ns, textStyle, paragraph, nativeSections);
        }

        private static void WriteCharSection(XmlWriter writer, string ns, VisioTextStyle? textStyle,
            VisioTextSectionSource? source = null, IEnumerable<XElement>? nativeSections = null) {
            // A complex native row set owns its formatting. A separate typed row
            // would duplicate row identities and corrupt the saved document.
            if (nativeSections?.Any(section => IsCharacterSection((string?)section.Attribute("N"))) == true) return;
            if (source != null) {
                WriteTextSectionSource(writer, ns, textStyle, source, character: true);
                return;
            }
            if (!HasCharFormatting(textStyle)) {
                return;
            }

            writer.WriteStartElement("Section", ns);
            writer.WriteAttributeString("N", "Character");
            writer.WriteStartElement("Row", ns);
            writer.WriteAttributeString("IX", "0");

            if (textStyle!.FontFaceId.HasValue) {
                WriteCell(writer, ns, "Font", textStyle.FontFaceId.Value);
            }

            if (textStyle.Color.HasValue) {
                WriteCellValue(writer, ns, "Color", textStyle.Color.Value.ToVisioHex());
            }

            if (textStyle.FontSizePoints.HasValue) {
                WriteCell(writer, ns, "Size", textStyle.FontSizePoints.Value / 72D, "PT", null);
            }

            if (TryGetCharStyleValue(textStyle, out int styleValue)) {
                WriteCell(writer, ns, "Style", styleValue);
            }

            if (textStyle.UnderlineStyle.HasValue) {
                WriteCell(writer, ns, "DblUnderline", textStyle.UnderlineStyle.Value == OfficeIMO.OfficeTextDecorationStyle.Double ? 1 : 0);
            }

            if (textStyle.StrikethroughStyle.HasValue) {
                WriteCell(writer, ns, "Strikethru", textStyle.StrikethroughStyle.Value == OfficeIMO.OfficeTextDecorationStyle.Single ? 1 : 0);
                WriteCell(writer, ns, "DoubleStrikethrough", textStyle.StrikethroughStyle.Value == OfficeIMO.OfficeTextDecorationStyle.Double ? 1 : 0);
            }

            if (textStyle.Capitalization.HasValue) {
                WriteCell(writer, ns, "Case", (int)textStyle.Capitalization.Value);
            }

            if (textStyle.Baseline.HasValue) {
                WriteCell(writer, ns, "Pos", (int)textStyle.Baseline.Value);
            }

            writer.WriteEndElement();
            writer.WriteEndElement();
        }

        private static void WriteParaSection(XmlWriter writer, string ns, VisioTextStyle? textStyle,
            VisioTextSectionSource? source = null, IEnumerable<XElement>? nativeSections = null) {
            if (nativeSections?.Any(section => IsParagraphSection((string?)section.Attribute("N"))) == true) return;
            if (source != null) {
                WriteTextSectionSource(writer, ns, textStyle, source, character: false);
                return;
            }
            if (textStyle?.HorizontalAlignment == null) {
                return;
            }

            writer.WriteStartElement("Section", ns);
            writer.WriteAttributeString("N", "Paragraph");
            writer.WriteStartElement("Row", ns);
            writer.WriteAttributeString("IX", "0");
            WriteCell(writer, ns, "HorzAlign", VisioDrawingTextAlignment.ToHorzAlignCell(textStyle.HorizontalAlignment.Value));
            writer.WriteEndElement();
            writer.WriteEndElement();
        }

        private static bool HasCharFormatting(VisioTextStyle? textStyle) {
            return textStyle != null &&
                   (textStyle.FontFaceId.HasValue ||
                    !string.IsNullOrWhiteSpace(textStyle.FontFamily) ||
                    textStyle.Color.HasValue ||
                    textStyle.FontSizePoints.HasValue ||
                    textStyle.Bold.HasValue ||
                    textStyle.Italic.HasValue ||
                    textStyle.UnderlineStyle.HasValue ||
                    textStyle.StrikethroughStyle.HasValue ||
                    textStyle.SmallCaps.HasValue ||
                    textStyle.Capitalization.HasValue ||
                    textStyle.Baseline.HasValue);
        }

        private static bool TryGetCharStyleValue(VisioTextStyle textStyle, out int styleValue) {
            bool hasAny = false;
            styleValue = 0;
            if (textStyle.Bold.HasValue) {
                hasAny = true;
                if (textStyle.Bold.Value) {
                    styleValue |= 1;
                }
            }

            if (textStyle.Italic.HasValue) {
                hasAny = true;
                if (textStyle.Italic.Value) {
                    styleValue |= 2;
                }
            }

            if (textStyle.UnderlineStyle.HasValue) {
                hasAny = true;
                if (textStyle.UnderlineStyle.Value == OfficeIMO.OfficeTextDecorationStyle.Single) {
                    styleValue |= 4;
                }
            }

            if (textStyle.SmallCaps.HasValue) {
                hasAny = true;
                if (textStyle.SmallCaps.Value) {
                    styleValue |= 8;
                }
            }

            return hasAny;
        }
    }
}
