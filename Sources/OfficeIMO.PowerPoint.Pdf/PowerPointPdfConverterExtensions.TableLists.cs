using PdfCore = OfficeIMO.Pdf;
using PptCore = OfficeIMO.PowerPoint;

namespace OfficeIMO.PowerPoint.Pdf;

public static partial class PowerPointPdfConverterExtensions {
    private static PdfCore.PdfTextRun CreatePdfTableCellListMarker(
        PptCore.PowerPointTableCell cell, PptCore.PowerPointParagraph paragraph, string marker,
        string? fallbackFontFamily, double fallbackFontSize, int slideNumber, PowerPointPdfExportOptions options,
        IReadOnlyList<OfficeXmlNode> tableDefaults) {
        OfficeXmlNode properties = paragraph.Element.Child(DrawingNamespace, "r").Child(DrawingNamespace, "rPr");
        PdfCore.PdfTextRun inherited = CreatePdfTableCellTextRun(cell, paragraph.Element,
            properties, marker, fallbackFontFamily, slideNumber, options, tableDefaults, fallbackFontSize);
        string? family = paragraph.BulletFontFamily ?? inherited.FontFamily;
        double? size = paragraph.BulletSize?.ToPoints();
        if (!size.HasValue && paragraph.BulletSizePercent is int percent)
            size = ((inherited.FontSize?.ToPoints()) ?? fallbackFontSize) * percent / 100d;
        if (size <= 0d) size = null;
        return new PdfCore.PdfTextRun(marker, bold: inherited.Bold, italic: inherited.Italic,
            color: inherited.Color, fontSize: ((double?)(size ?? (inherited.FontSize?.ToPoints())) is double physicalLength1 ? global::OfficeIMO.OfficeLength.Points(physicalLength1) : (global::OfficeIMO.OfficeLength?)null),
            standardFont: MapFont(family), fontFamily: family);
    }
}
