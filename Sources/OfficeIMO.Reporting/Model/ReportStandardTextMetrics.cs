using OfficeIMO.Drawing;

namespace OfficeIMO.Reporting.Model;

/// <summary>Measures single-line text with the standard Helvetica metrics that Arial and its substitutes share.</summary>
internal static class ReportStandardTextMetrics {
    internal static double PortableWidth1000(string text, double fontSize, OfficeFontStyle style) {
        var font = new OfficeFontInfo("Helvetica", fontSize, style);
        var face = (style & OfficeFontStyle.Bold) != 0 ? OfficeStandardFontFace.HelveticaBold : OfficeStandardFontFace.Helvetica;
        double width1000 = 0;
        foreach (char character in text) {
            if (char.GetUnicodeCategory(character) == System.Globalization.UnicodeCategory.Format) continue;
            if (OfficeStandardFontMetrics.TryGetWidth1000(face, character, out int advance)) width1000 += advance;
            else width1000 += OfficeTextMeasurer.GetCharacterWidthFactor(character, font) * 1000;
        }
        return width1000;
    }

    /// <summary>Returns the advance width in thousandths of an em, or false when a character has no standard metric.</summary>
    internal static bool TryMeasureWidth1000(string text, bool bold, out double width1000) {
        var face = bold ? OfficeStandardFontFace.HelveticaBold : OfficeStandardFontFace.Helvetica;
        width1000 = 0;
        foreach (char character in text) {
            if (!OfficeStandardFontMetrics.TryGetWidth1000(face, character, out int advance)) return false;
            width1000 += advance;
        }
        return true;
    }
}
