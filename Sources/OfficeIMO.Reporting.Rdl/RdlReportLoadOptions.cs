namespace OfficeIMO.Reporting.Rdl;

/// <summary>Settings for loading RDL and RDLC files.</summary>
[PowerForge.Fluent.Fluent]
public sealed class RdlReportLoadOptions {
    /// <summary>Receives the report once when a load completes, including when there are no diagnostics.</summary>
    public Action<OfficeConversionReport>? OnReport { get; set; }

    /// <summary>New settings with lower size limits for files from outside sources. Change them freely.</summary>
    public static RdlReportLoadOptions UntrustedDefaults => new() { MaxInputBytes = 4L * 1024 * 1024, MaxXmlCharacters = 1_000_000 };

    /// <summary>Gets or sets the most bytes read from the file or stream. The default is 16 MiB.</summary>
    public long MaxInputBytes { get; set; } = 16L * 1024 * 1024;

    /// <summary>Gets or sets the most characters the XML reader accepts in the document. The default is 4,000,000.</summary>
    public long MaxXmlCharacters { get; set; } = RdlReport.MaxXmlCharacters;

    internal void Validate() {
        ArgumentOutOfRangeException.ThrowIfLessThan(MaxInputBytes, 1);
        ArgumentOutOfRangeException.ThrowIfLessThan(MaxXmlCharacters, 1);
    }

    /// <summary>The bytes to read: no supported encoding needs more than four bytes per character or a longer byte order mark.</summary>
    internal long ReadLimit => Math.Min(MaxInputBytes, MaxXmlCharacters > (long.MaxValue - 4) / 4 ? long.MaxValue : 4 * MaxXmlCharacters + 4);
}
