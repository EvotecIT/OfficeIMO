namespace OfficeIMO.Reader.FormatInternals;

/// <summary>Maps neutral Reader admission settings to the canonical package security owner.</summary>
internal static partial class OpenXmlReaderAdmission {
    /// <summary>
    /// Reports a structurally damaged package as damaged content rather than a general I/O failure: one the Open XML SDK
    /// cannot open, or one the package security check rejects as malformed. Policy and size rejections keep their codes.
    /// </summary>
    internal static string? ClassifyReadError(Exception exception) =>
        exception is DocumentFormat.OpenXml.Packaging.OpenXmlPackageException
            ? ReaderErrorCodes.InvalidContent : ClassifyMalformedPackage(exception);
}
