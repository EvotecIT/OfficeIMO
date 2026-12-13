namespace OfficeIMO.Printing;

/// <summary>Recognizes printer URIs among printer names.</summary>
internal static class PrinterAddress {
    /// <summary>Returns true for an ipp:// or ipps:// name; such a name must be a valid printer URI.</summary>
    internal static bool TryGetIppUri(string printerName, string parameter, out Uri? uri) {
        uri = null;
        if (!printerName.StartsWith("ipp://", StringComparison.OrdinalIgnoreCase) && !printerName.StartsWith("ipps://", StringComparison.OrdinalIgnoreCase)) return false;
        if (!Uri.TryCreate(printerName, UriKind.Absolute, out Uri? parsed) || string.IsNullOrEmpty(parsed.Host) ||
            !string.IsNullOrEmpty(parsed.UserInfo) || !string.IsNullOrEmpty(parsed.Fragment) || parsed.AbsoluteUri.Length > 1023)
            throw new ArgumentException("A printer URI needs a host and cannot contain credentials or a fragment.", parameter);
        uri = parsed;
        return true;
    }
}
