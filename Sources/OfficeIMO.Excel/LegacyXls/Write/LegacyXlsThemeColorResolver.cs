using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Drawing;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.Excel.Utilities;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel.LegacyXls.Write {
    /// <summary>Thin BIFF adapter over the workbook's canonical SpreadsheetML color resolver.</summary>
    internal sealed class LegacyXlsThemeColorResolver {
        private OfficeXmlNode _themeElements;
        private ExcelDocument? _document;

        private LegacyXlsThemeColorResolver(ExcelDocument document) => _document = document;

        internal static LegacyXlsThemeColorResolver Create(ExcelDocument document) {
            ArgumentNullException.ThrowIfNull(document);
            return new LegacyXlsThemeColorResolver(document);
        }

        private OfficeXmlNode ThemeElements {
            get {
                if (_document is { } document) {
                    // Parsing a workbook theme is unnecessary until a cell actually uses it.
                    _themeElements = ExcelPartRef.Workbook(document).Theme.Root.Child(OfficeXmlNamespaces.DrawingML, "themeElements");
                    _document = null;
                }
                return _themeElements;
            }
        }

        /// <summary>
        /// The typeface a theme font shows. A stored name is kept when the theme lists it for any script or has no such
        /// font; otherwise the theme changed after the name was stored, and its Latin typeface applies.
        /// </summary>
        internal string ResolveFontName(string storedName, string? scheme) {
            if (scheme is not ("major" or "minor")) return storedName;
            OfficeXmlNode fonts = ThemeElements.Child(OfficeXmlNamespaces.DrawingML, "fontScheme").Child(OfficeXmlNamespaces.DrawingML, scheme + "Font");
            string? latin = fonts.Child(OfficeXmlNamespaces.DrawingML, "latin").Attribute("typeface");
            if (string.IsNullOrWhiteSpace(latin)) return storedName;
            foreach (OfficeXmlNode font in fonts.Children()) {
                if (string.Equals(font.Attribute("typeface"), storedName, StringComparison.OrdinalIgnoreCase)) return storedName;
            }
            return latin!;
        }

        internal bool TryResolve(uint themeIndex, double? tint, out string? argb) {
            OfficeColor? color = OfficeOpenXmlThemeColorResolver.ResolveSpreadsheetThemeColor(
                ThemeElements.Child(OfficeXmlNamespaces.DrawingML, "clrScheme"), themeIndex);
            argb = color?.ToArgbHex();
            if (argb != null && tint.HasValue && Math.Abs(tint.Value) > double.Epsilon) {
                argb = ExcelThemeColorResolver.ApplySpreadsheetTint(argb, tint.Value);
            }
            return argb != null;
        }
    }
}
