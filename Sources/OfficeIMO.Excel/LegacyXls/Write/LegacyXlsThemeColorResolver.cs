using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Drawing;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.Excel.Utilities;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel.LegacyXls.Write {
    /// <summary>Thin BIFF adapter over the workbook's canonical SpreadsheetML color resolver.</summary>
    internal sealed class LegacyXlsThemeColorResolver {
        private OfficeXmlNode _colorScheme;
        private ExcelDocument? _document;

        private LegacyXlsThemeColorResolver(ExcelDocument document) => _document = document;

        internal static LegacyXlsThemeColorResolver Create(ExcelDocument document) {
            ArgumentNullException.ThrowIfNull(document);
            return new LegacyXlsThemeColorResolver(document);
        }

        private static OfficeXmlNode FindColorScheme(OfficeXmlNode theme) =>
            theme.Child(OfficeXmlNamespaces.DrawingML, "themeElements").Child(OfficeXmlNamespaces.DrawingML, "clrScheme");

        internal bool TryResolve(uint themeIndex, double? tint, out string? argb) {
            if (_document is { } document) {
                // Parsing a workbook theme is unnecessary until a cell actually uses a theme color.
                _colorScheme = FindColorScheme(ExcelPartRef.Workbook(document).Theme.Root);
                _document = null;
            }

            OfficeColor? color = OfficeOpenXmlThemeColorResolver.ResolveSpreadsheetThemeColor(_colorScheme, themeIndex);
            argb = color?.ToArgbHex();
            if (argb != null && tint.HasValue && Math.Abs(tint.Value) > double.Epsilon) {
                argb = ExcelThemeColorResolver.ApplySpreadsheetTint(argb, tint.Value);
            }
            return argb != null;
        }
    }
}
