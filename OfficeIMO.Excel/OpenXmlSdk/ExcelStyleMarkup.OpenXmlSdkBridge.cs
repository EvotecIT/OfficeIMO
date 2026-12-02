using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.Excel.Utilities;
using OfficeIMO.OpenXml.Internal;
using A = DocumentFormat.OpenXml.Drawing;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private static bool HasUnknownConditionalAttributes(OfficeXmlNode node) =>
            node.SdkElement is OpenXmlElement element && element.ExtendedAttributes.Any();

        private static bool IsUnknownConditionalMarkup(OfficeXmlNode node) => node.SdkElement is OpenXmlUnknownElement;

        private static ExcelCellBorderInfo? BuildBorderSnapshot(Border? border, WorkbookPart? workbook) =>
            BuildBorderSnapshot(OfficeXmlNode.FromSdk(border), color => ExcelThemeColorResolver.Resolve(color.SdkElement as Color, workbook));
    }

    internal static partial class ExcelOpenXmlFontProperty {
        internal static bool IsEnabled(BooleanPropertyType? property) =>
            IsEnabled(property != null, property?.Val?.Value);

        internal static bool IsUnderlineEnabled(Underline? underline) =>
            IsUnderlineEnabled(underline != null, underline?.Val?.InnerText);
    }

    internal static partial class ExcelColor {
        internal static Color ToSpreadsheetColor(OfficeColor color, OfficeTheme? theme = null) {
            ExcelStyleColor value = ExcelStyleColor.From(color, theme);
            return value.Attribute == "theme"
                ? new Color { Theme = uint.Parse(value.Value, System.Globalization.CultureInfo.InvariantCulture) }
                : new Color { Rgb = value.Value };
        }

        internal static OfficeColor? FromSpreadsheetColor(Color? color, string? resolvedArgb) =>
            FromSpreadsheetColor(color?.Theme?.Value, color?.Tint?.Value, color?.Rgb?.Value, resolvedArgb);
    }
}

namespace OfficeIMO.Excel.Utilities {
    internal static partial class ExcelThemeColorResolver {
        internal static string? Resolve(OpenXmlElement? color, WorkbookPart? workbook) =>
            color is ColorType spreadsheet ? Resolve(spreadsheet, workbook) : null;

        internal static string? Resolve(
            ColorType? color,
            WorkbookPart? workbook,
            IReadOnlyDictionary<uint, string>? indexedColorOverrides = null,
            IReadOnlyList<RgbColor>? workbookIndexedPalette = null) {
            if (color == null) return null;
            return Resolve(color.Rgb?.Value, color.Theme?.Value, color.Indexed?.Value, color.Tint?.Value, () => GetColorScheme(workbook), indexed => {
                if (indexedColorOverrides != null && indexedColorOverrides.TryGetValue(indexed, out string? custom)) return NormalizeArgb(custom);
                string? colorFromPalette = ReadPaletteColor(workbook, workbookIndexedPalette, indexed);
                return NormalizeArgb(colorFromPalette) ?? ResolveDefaultIndexedColor(indexed);
            });
        }

        internal static string? Resolve(A.SolidFill? fill, WorkbookPart? workbook) =>
            OfficeOpenXmlThemeColorResolver.ResolveColor(OfficeXmlNode.FromSdk(fill), GetColorScheme(workbook))?.ToArgbHex();

        internal static string? ResolveTheme(uint themeIndex, double? tint, WorkbookPart? workbook) =>
            ResolveTheme(themeIndex, tint, GetColorScheme(workbook));

        private static string? ReadPaletteColor(WorkbookPart? workbook, IReadOnlyList<RgbColor>? workbookIndexedPalette, uint indexed) {
            if (workbookIndexedPalette != null) return indexed < workbookIndexedPalette.Count ? workbookIndexedPalette[(int)indexed].Rgb?.Value : null;
            OfficeXmlNode styles = ExcelDocument.ReadWorkbookStyles(ExcelPartRef.FromSdk(workbook));
            OfficeXmlNode palette = ExcelStylesheet.StyleCollection(ExcelStylesheet.StyleCollection(styles, "colors"), "indexedColors");
            return IndexedColor(palette, indexed);
        }

        private static OfficeXmlNode GetColorScheme(WorkbookPart? workbook) =>
            FindColorScheme(ExcelPartRef.FromSdk(workbook).Theme.Root);
    }

    internal static partial class ExcelGradientFillResolver {
        internal static bool TryResolveSimpleLinearGradient(Fill? fill, WorkbookPart? workbook, out ExcelGradientFillInfo gradient) =>
            TryResolveSimpleLinearGradient(OfficeXmlNode.FromSdk(fill),
                color => ExcelThemeColorResolver.Resolve(color.SdkElement as Color, workbook), out gradient);
    }
}

namespace OfficeIMO.Excel.Xlsb.Projection {
    internal static partial class XlsbStylesheetProjector {
        internal static RunProperties CreateRunProperties(Model.XlsbFont font) {
            const int spreadsheet = OfficeIMO.Core.Internal.OpenXml.OfficeXmlNamespaces.SpreadsheetML;
            OfficeXmlNode properties = ExcelStylesheet.Parse(Array.Empty<byte>()).Root.CreateElement(spreadsheet, "rPr");
            XlsbStylesheetMarkup.WriteFont(properties, font, run: true);
            return new RunProperties(Encoding.UTF8.GetString(properties.OuterXml()));
        }
    }
}
