using OfficeIMO.Drawing;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Html.Pdf;

internal static partial class HtmlPdfRenderedConverter {
    private const int MaximumReusedTextMeasurements = 4096;
    private const int MaximumReusedMeasurementTextLength = 256;

    /// <summary>Reuses short built-in measurements within one prepared conversion and font configuration.</summary>
    /// <remarks>
    /// Caller shaping providers retain their ordinary callback behavior. Installed host faces that a
    /// measurement registers change the measurement fonts, which starts a new generation, and a family
    /// is attempted at most once per conversion, so a repeated request gives the remembered answer.
    /// </remarks>
    private static Func<string, OfficeFontInfo, OfficeFontFaceDescriptor, TValue?> ReuseTextMeasurement<TValue>(
        HtmlPdfExportOptions options,
        PdfCore.PdfCreateOptions measurementOptions,
        Func<string, OfficeFontInfo, OfficeFontFaceDescriptor, TValue?> measure) where TValue : struct {
        if (options.TextShapingProvider != null) return measure;

        var results = new Dictionary<(string Text, OfficeFontInfo Font, OfficeFontFaceDescriptor Face), TValue?>();
        PdfCore.PdfCreateOptions? fontSnapshot = null;
        return (text, font, descriptor) => {
            if (text.Length > MaximumReusedMeasurementTextLength
                || font.FamilyName.Length > MaximumReusedMeasurementTextLength) {
                return measure(text, font, descriptor);
            }

            var key = (text, font, descriptor);
            if (results.TryGetValue(key, out TValue? found) && !RefreshFontSnapshot()) return found;

            TValue? value = measure(text, font, descriptor);
            // Fallback planning may have registered a face while measuring. Never
            // keep earlier decisions across that change, even within one request.
            RefreshFontSnapshot();
            // A long table measures more distinct strings than one bounded generation holds.
            // Start a new generation rather than stop reusing, so later width passes still hit.
            // Text that no registered face covers is remembered too: layout asks for it just as often.
            if (results.Count >= MaximumReusedTextMeasurements) results.Clear();
            results[key] = value;
            return value;
        };

        bool RefreshFontSnapshot() {
            if (fontSnapshot != null && fontSnapshot.HasSameMeasurementFonts(measurementOptions)) return false;
            results.Clear();
            fontSnapshot = measurementOptions.CreateTextMeasurementSnapshot();
            return true;
        }
    }
}
