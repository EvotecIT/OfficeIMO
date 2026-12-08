namespace OfficeIMO.Workflows;

/// <summary>
/// Works out where a Windows queue's printer answers IPP, from what the spooler records about its port. Kept free of Windows calls so
/// it can be checked on every platform.
/// </summary>
internal static class WindowsPrinterAddress {
    /// <summary>The IPP Everywhere printer path (PWG 5100.14).</summary>
    private const string PrintPath = "/ipp/print";

    /// <summary>
    /// Printer URIs to ask, most secure first. An IPP port already names its printer URI. A WSD port names only the device's WSD address,
    /// which Windows keeps as the queue's location, and a Standard TCP/IP port names its host; those devices are asked at the IPP Everywhere
    /// path, over TLS first.
    /// </summary>
    /// <param name="portName">The queue's port list, comma-separated as the spooler reports it.</param>
    /// <param name="location">The queue's location text.</param>
    /// <param name="tcpHost">The host name or address of a Standard TCP/IP port, or null.</param>
    internal static IReadOnlyList<Uri> Candidates(string portName, string? location, string? tcpHost) {
        string[] ports = portName.Split(',').Select(port => port.Trim()).Where(port => port.Length > 0).ToArray();
        foreach (string port in ports) {
            if (Uri.TryCreate(port, UriKind.Absolute, out Uri? named) && PrinterUri(named) is Uri printer) return [printer];
        }
        string? host = null;
        if (ports.Any(port => port.StartsWith("WSD-", StringComparison.OrdinalIgnoreCase)) &&
            Uri.TryCreate(location?.Trim(), UriKind.Absolute, out Uri? device) &&
            (device!.Scheme == Uri.UriSchemeHttp || device.Scheme == Uri.UriSchemeHttps)) {
            host = device.Host;
        } else if (tcpHost is not null) {
            host = tcpHost.Trim();
        }
        if (host is null || Uri.CheckHostName(host.Trim('[', ']')) is UriHostNameType.Unknown or UriHostNameType.Basic) return [];
        return [Build("ipps", host), Build("ipp", host)];
    }

    /// <summary>An IPP port's URI as a printer URI: http becomes ipp and https becomes ipps, keeping the port and path.</summary>
    private static Uri? PrinterUri(Uri port) {
        string? scheme = port.Scheme switch {
            "ipp" or "http" => "ipp",
            "ipps" or "https" => "ipps",
            _ => null
        };
        if (scheme is null || port.Host.Length == 0 || port.UserInfo.Length > 0) return null;
        // An http port keeps its port number explicitly, since ipp:// alone means 631.
        return new UriBuilder(scheme, port.Host, port.Port > 0 ? port.Port : -1, port.AbsolutePath).Uri;
    }

    private static Uri Build(string scheme, string host) => new UriBuilder(scheme, host, -1, PrintPath).Uri;
}
