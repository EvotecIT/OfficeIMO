/// <summary>Test helpers for PDF options built before the export options that carry them.</summary>
internal static class PdfCreateOptionsTestExtensions {
    /// <summary>Adds settings to PDF options a test already built (or new ones when null), inside an object initializer.</summary>
    internal static OfficeIMO.Pdf.PdfCreateOptions With(this OfficeIMO.Pdf.PdfCreateOptions? options, System.Action<OfficeIMO.Pdf.PdfCreateOptions> configure) {
        options ??= new OfficeIMO.Pdf.PdfCreateOptions();
        configure(options);
        return options;
    }

    /// <summary>Keeps the resource policy, body font and text fallbacks of the PDF options being replaced.</summary>
    internal static OfficeIMO.Pdf.PdfCreateOptions KeepingResourcesOf(this OfficeIMO.Pdf.PdfCreateOptions options, OfficeIMO.Pdf.PdfCreateOptions previous) {
        options.ResourcePolicy = previous.ResourcePolicy;
        options.FontFamily = previous.FontFamily;
        options.TextFallbacks = previous.TextFallbacks;
        return options;
    }
}
