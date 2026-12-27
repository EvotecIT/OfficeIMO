namespace OfficeIMO.Pdf;

internal static class PdfPageNumberFormatter {
    internal static string FormatInDashes(int number, PdfPageNumberStyle style) => "- " + Format(number, style) + " -";

    internal static string Format(int number, PdfPageNumberStyle style) {
        Guard.PageNumberStyle(style, nameof(style));
        if (number < 0)
            throw new ArgumentOutOfRangeException(nameof(number), "PDF page number must not be negative.");
        // Letters and Roman numerals have no zero.
        if (number == 0) return "0";
        OfficeIMO.Core.OfficeNumberStyle commonStyle = style switch {
            PdfPageNumberStyle.Arabic => OfficeIMO.Core.OfficeNumberStyle.Decimal,
            PdfPageNumberStyle.LowerRoman => OfficeIMO.Core.OfficeNumberStyle.LowerRoman,
            PdfPageNumberStyle.UpperRoman => OfficeIMO.Core.OfficeNumberStyle.UpperRoman,
            PdfPageNumberStyle.LowerLetter => OfficeIMO.Core.OfficeNumberStyle.LowerLetter,
            PdfPageNumberStyle.UpperLetter => OfficeIMO.Core.OfficeNumberStyle.UpperLetter,
            _ => throw new ArgumentException("Unsupported PDF page number style.", nameof(style))
        };
        return OfficeIMO.Core.OfficeNumberFormatter.Format(number, commonStyle);
    }
}
