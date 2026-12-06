namespace OfficeIMO.Reporting;

/// <summary>Identifies a report that cannot be loaded, prepared, or run for the requested profile.</summary>
public sealed class ReportException : InvalidOperationException {
    internal ReportException(string code, string location, string message, Exception? inner = null)
        : base(message, inner) {
        Code = code;
        Location = location;
    }

    /// <summary>Gets the stable diagnostic code.</summary>
    public string Code { get; }

    /// <summary>Gets the report scope or source location associated with the diagnostic.</summary>
    public string Location { get; }
}
