using OfficeIMO.Drawing;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.Excel.Utilities;
using OfficeIMO.OpenDocument;

namespace OfficeIMO.Excel.OpenDocument;

public static partial class ExcelOdsConverterExtensions {
    // Workbook font zero defines column units independently of individually styled cells.
    private static void ExportWorkbookDefaultFont(ExcelDocument source, OdsDocument target) {
        if (source.GetWorkbookDefaultFontInfo() is not OfficeFontInfo font) return;
        OdfStyle style = target.Styles.GetOrCreateDefault(OdfStyleFamily.TableCell);
        style.FontFamily = font.FamilyName;
        style.FontSize = OfficeLength.Points(font.Size);
        style.Bold = font.IsBold;
        style.Italic = font.IsItalic;
    }

    private static double GetColumnDigitWidth(ExcelDocument document) =>
        ExcelColumnGeometry.GetMaximumDigitWidth(ExcelDocument.ReadWorkbookStyles(ExcelPartRef.Workbook(document)), out _);

    private static void ImportWorkbookDefaultFont(OdsDocument source, ExcelDocument target) {
        // Unstyled cells use the style called Default, as cells of an Excel workbook use its first font.
        OdfStyle? style = source.Styles.Find(OdfStyleFamily.TableCell, "Default") is { FontFamily: not null } named
            ? named : source.Styles.FindDefault(OdfStyleFamily.TableCell);
        if (style == null) return;
        string? family = OdfFontFamilySyntax.TryParse(style.FontFamily, out OdfFontFamilySyntax? parsed)
            ? parsed!.PrimaryFamily : null;
        double? size = style.FontSizeValue.HasValue
            ? OdfTextStyleResolver.ResolveFontSize(source.Styles.Resolve(style)) : null;
        target.SetWorkbookDefaultFont(family, size, style.Bold, style.Italic);
    }
}
