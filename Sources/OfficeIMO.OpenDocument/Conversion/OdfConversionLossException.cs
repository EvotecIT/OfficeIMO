namespace OfficeIMO.OpenDocument;

/// <summary>Exception retaining the complete conversion report rejected by a loss policy.</summary>
public sealed class OdfConversionLossException : OfficeConversionException {
    /// <summary>Creates an exception for the rejected report.</summary>
    public OdfConversionLossException(OdfConversionReport report, string message) : base(message, report) {
        Report = report;
    }

    /// <summary>Complete feature-level conversion evidence.</summary>
    public new OdfConversionReport Report { get; }
}
