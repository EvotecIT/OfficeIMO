using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Drawing;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    public partial class ExcelDocument {
        /// <summary>
        /// Gets the workbook's default font: font zero of the stylesheet, which defines the character unit of column
        /// widths and the text of cells without their own font. Null when the stylesheet declares no font name.
        /// </summary>
        public OfficeFontInfo? DefaultFont => GetWorkbookDefaultFontInfo();

        /// <summary>
        /// Returns workbook font zero, which native worksheet column units use
        /// independently of cell formatting and named style-format references.
        /// </summary>
        internal OfficeFontInfo? GetWorkbookDefaultFontInfo() {
            if (TryReadOwnedPackage((package, workbook) => {
                string? styles = package.GetRelatedPartName(workbook.WorkbookPartName, StylesRelationshipType);
                return styles != null && package.PartExists(styles) ? ReadDefaultFont(ReadPartRoot(package, styles)) : null;
            }, out OfficeFontInfo? owned)) return owned;

            return ReadDefaultFont(ExcelDocument.ReadWorkbookStyles(ExcelPartRef.Workbook(this)));
        }

        internal static OfficeFontInfo? ReadDefaultFont(OfficeXmlNode styles) {
            const int ns = OfficeXmlNamespaces.SpreadsheetML;
            OfficeXmlNode font = styles.Child(ns, "fonts").Child(ns, "font");
            string? name = font.Child(ns, "name").Attribute("val");
            if (string.IsNullOrWhiteSpace(name)) return null;

            OfficeFontStyle face = OfficeFontStyle.Regular;
            OfficeXmlNode bold = font.Child(ns, "b");
            OfficeXmlNode italic = font.Child(ns, "i");
            OfficeXmlNode underline = font.Child(ns, "u");
            if (bold.Exists && (bold.BooleanAttribute("val") ?? true)) face |= OfficeFontStyle.Bold;
            if (italic.Exists && (italic.BooleanAttribute("val") ?? true)) face |= OfficeFontStyle.Italic;
            if (underline.Exists && underline.Attribute("val") != "none") face |= OfficeFontStyle.Underline;
            return new OfficeFontInfo(name!, font.Child(ns, "sz").DoubleAttribute("val") ?? 11D, face);
        }
    }
}
