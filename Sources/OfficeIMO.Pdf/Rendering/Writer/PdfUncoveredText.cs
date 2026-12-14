using System.Globalization;
using System.Text;

namespace OfficeIMO.Pdf;

/// <summary>
/// Chooses what a PDF paints for a text element no available font covers, and words the finding. Every export
/// to PDF uses it, so the same character looks, reads and reports the same whatever the source format is.
/// </summary>
internal static class PdfUncoveredText {
    private static readonly string[] Marks = { "\u25A1", "\uFFFD", "?" };

    /// <summary>
    /// Returns the text to paint: the element's base character, its Unicode compatibility form, or a missing-glyph
    /// mark, whichever the fonts cover first. Empty when they do not even cover a question mark.
    /// </summary>
    internal static string ChooseReplacement(string element, Func<string, bool> isCovered) {
        foreach (string candidate in Candidates(element)) if (isCovered(candidate)) return candidate;
        return string.Empty;
    }

    private static IEnumerable<string> Candidates(string element) {
        // A base character without its marks or emoji modifiers still says more than a box.
        string baseScalar = element.Substring(0, char.IsSurrogatePair(element, 0) ? 2 : 1);
        if (baseScalar.Length != element.Length) yield return baseScalar;
        // An unpaired surrogate has no compatibility form and cannot be normalized.
        string compatibility = OfficeIMO.Drawing.OfficeTextElements.Enumerate(element).Any(static part => char.IsSurrogate(part, 0) && !char.IsSurrogatePair(part, 0))
            ? element : element.Normalize(NormalizationForm.FormKC);
        if (compatibility != element && !compatibility.Any(static character => char.IsWhiteSpace(character) || char.IsControl(character)))
            yield return compatibility;
        foreach (string mark in Marks) yield return mark;
    }

    /// <summary>The finding for one replaced element. It names the source characters, which stay available for extraction.</summary>
    internal static string DescribeReplacement(string element) {
        var codePoints = new StringBuilder();
        for (int index = 0; index < element.Length; index++) {
            bool pair = char.IsSurrogatePair(element, index);
            int scalar = pair ? char.ConvertToUtf32(element, index) : element[index];
            if (pair) index++;
            if (codePoints.Length != 0) codePoints.Append(' ');
            codePoints.Append("U+").Append(scalar.ToString("X4", CultureInfo.InvariantCulture));
        }
        return "No available font can paint " + codePoints +
            "; a simpler or replacement glyph was painted and the source text kept for extraction.";
    }
}
