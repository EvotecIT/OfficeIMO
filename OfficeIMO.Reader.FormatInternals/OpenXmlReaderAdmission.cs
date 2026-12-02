namespace OfficeIMO.Reader.FormatInternals;

/// <summary>Maps neutral Reader admission settings to the canonical package security owner.</summary>
internal static partial class OpenXmlReaderAdmission {
    /// <summary>
    /// Reports a structurally damaged package as damaged content rather than a general I/O failure: one the package
    /// reader cannot open, or one the package security check rejects as malformed. Policy and size rejections keep their codes.
    /// </summary>
    internal static string? ClassifyReadError(Exception exception) =>
        IsPackageFormatException(exception) ? ReaderErrorCodes.InvalidContent : ClassifyMalformedPackage(exception);

    // Matched by name so Reader does not compile against a package library; an engine that still opens packages
    // through one reports a damaged package with an exception of this name.
    private static bool IsPackageFormatException(Exception exception) =>
        string.Equals(exception.GetType().Name, "OpenXmlPackageException", StringComparison.Ordinal);
}
