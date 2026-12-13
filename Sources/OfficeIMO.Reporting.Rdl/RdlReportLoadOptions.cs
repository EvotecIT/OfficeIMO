namespace OfficeIMO.Reporting.Rdl;

/// <summary>Settings for loading RDL and RDLC files.</summary>
public sealed class RdlReportLoadOptions {
    /// <summary>New settings with a lower size limit for files from outside sources. Change them freely.</summary>
    public static RdlReportLoadOptions UntrustedDefaults => new() { MaxInputCharacters = 1_000_000 };

    /// <summary>Gets or sets the maximum number of characters in the file.</summary>
    public int MaxInputCharacters { get; set; } = RdlReport.MaxXmlCharacters;

    internal void Validate() => ArgumentOutOfRangeException.ThrowIfLessThan(MaxInputCharacters, 1);
}
