namespace OfficeIMO.OpenDocument;

internal static class OdfConversionResultAssertions {
    /// <summary>Accepts approximations, and throws when a source feature was skipped or unsupported.</summary>
    internal static OdfConversionResult<T> RequireSupported<T>(this OdfConversionResult<T> result) where T : class {
        result.Report.RequireNoSkippedOrUnsupported();
        return result;
    }
}
