namespace OfficeIMO.Reporting;

/// <summary>The viewer details that report formulas may read. Leave out any value that should remain private.</summary>
public sealed class ReportUser {
    /// <summary>Creates the viewer details.</summary>
    /// <param name="name">The account name.</param>
    /// <param name="id">The account number.</param>
    /// <param name="timeZone">A report time zone string, for example <c>UTC,0</c>.</param>
    public ReportUser(string? name = null, int? id = null, string? timeZone = null) => (Name, Id, TimeZone) = (name, id, timeZone);

    /// <summary>Gets the account name.</summary>
    public string? Name { get; }

    /// <summary>Gets the account number.</summary>
    public int? Id { get; }

    /// <summary>Gets the report time zone string.</summary>
    public string? TimeZone { get; }
}
