using OfficeIMO.Drawing;

namespace OfficeIMO.Reporting.Model;

/// <summary>Measures single-line text with the standard Helvetica metrics that Arial and its substitutes share.</summary>
internal static class ReportStandardTextMetrics {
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
