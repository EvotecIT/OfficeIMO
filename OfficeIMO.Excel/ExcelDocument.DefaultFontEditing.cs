using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel;

public partial class ExcelDocument {
    private const int S = OfficeXmlNamespaces.SpreadsheetML;

    internal void SetWorkbookDefaultFont(string? family, double? size, bool? bold, bool? italic) {
        EnsureWorkbookThemeAndStyles();
        bool updated = EditWorkbookStyles(styles => {
            OfficeXmlNode font = ExcelStylesheet.StyleEntry(styles.Root, "fonts", "font", 0U);
            if (font.IsNone) return false;
            if (family != null) FontProperty(font, "name").SetAttribute("val", family);
            if (size.HasValue) FontProperty(font, "sz").SetDoubleAttribute("val", size);
            if (bold.HasValue) FontProperty(font, "b").SetBooleanAttribute("val", bold);
            if (italic.HasValue) FontProperty(font, "i").SetBooleanAttribute("val", italic);
            return true;
        });
        if (updated) MarkPackageDirty();
    }

    private static OfficeXmlNode FontProperty(OfficeXmlNode font, string name) {
        return font.GetOrAddChild(S, name, DefaultFontMarkup.ChildOrder);
    }

    private static class DefaultFontMarkup {
        internal static readonly OfficeXmlChildOrder ChildOrder = new(
            new[] { S, S, S, S, S, S, S, S, S, S, S, S, S, S, S },
            new[] { "b", "i", "strike", "condense", "extend", "outline", "shadow", "u", "vertAlign",
                "sz", "color", "name", "family", "charset", "scheme" });
    }
}
