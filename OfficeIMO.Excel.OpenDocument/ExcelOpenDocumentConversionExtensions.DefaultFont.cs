using OfficeIMO.Drawing;
using OfficeIMO.OpenDocument;

namespace OfficeIMO.Excel.OpenDocument;

public static partial class ExcelOpenDocumentConversionExtensions {
    // Workbook font zero defines column units independently of individually styled cells.
    private static void ExportWorkbookDefaultFont(ExcelDocument source, OdsDocument target) {
        if (source.GetWorkbookDefaultFontInfo() is not OfficeFontInfo font) return;
        OdfStyle style = target.Styles.GetOrCreateDefault(OdfStyleFamily.TableCell);
        style.FontFamily = font.FamilyName;
        style.FontSize = OdfLength.Points(font.Size);
        style.Bold = font.IsBold;
        style.Italic = font.IsItalic;
    }

    private static void ImportWorkbookDefaultFont(OdsDocument source, ExcelDocument target) {
        OdfStyle? style = source.Styles.FindDefault(OdfStyleFamily.TableCell);
        if (style == null) return;
        string? family = OdfFontFamilySyntax.TryParse(style.FontFamily, out OdfFontFamilySyntax? parsed)
            ? parsed!.PrimaryFamily : null;
        double? size = style.FontSize.HasValue
            ? OdfTextStyleResolver.ResolveFontSize(source.Styles.Resolve(style)) : null;
        target.SetWorkbookDefaultFont(family, size, style.Bold, style.Italic);
    }
}
