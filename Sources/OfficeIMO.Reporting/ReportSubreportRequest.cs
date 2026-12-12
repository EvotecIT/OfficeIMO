using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting;

/// <summary>Describes one subreport invocation whose child rows the application supplies.</summary>
/// <remarks>Separate invocations of the same child, such as one per parent detail row, receive separate requests.</remarks>
public sealed class ReportSubreportRequest {
    internal ReportSubreportRequest(ReportSubreportSite site, string childId, string childName, int? pageNumber,
        IReadOnlyDictionary<string, object> parameters, IReadOnlyDictionary<string, Type> columns, int? detailRowIndex) {
        (Site, ChildId, ChildName, PageNumber, Parameters, Columns, DetailRowIndex) =
            (site, childId, childName, pageNumber, parameters, columns, detailRowIndex);
    }

    internal ReportSubreportSite Site { get; }

    /// <summary>Gets the stable identity of the child definition, for example <c>Subdocument 1</c> for a native Crystal child.</summary>
    public string ChildId { get; }

    /// <summary>Gets the authored name of the child report.</summary>
    public string ChildName { get; }

    /// <summary>Gets the name of the parent section that places the subreport.</summary>
    public string SectionName => Site.SectionName;

    /// <summary>Gets the name of the parent object that invokes the subreport.</summary>
    public string ObjectName => Site.ObjectName;

    /// <summary>Gets the parent page number for a page-scoped invocation, or <see langword="null"/>.</summary>
    /// <remarks>A repeating positioned header prepares one snapshot per site, so its request has no page number.</remarks>
    public int? PageNumber { get; }

    /// <summary>Gets the zero-based parent detail row for a detail invocation, or <see langword="null"/>.</summary>
    public int? DetailRowIndex { get; }

    /// <summary>Gets the typed child parameter values bound from the parent's declared links.</summary>
    public IReadOnlyDictionary<string, object> Parameters { get; }

    /// <summary>Creates a caller-owned table for this specific invocation with the child input schema.</summary>
    public System.Data.DataTable CreateDataTable() => ReportInputTable.Create(ChildId, Columns);

    /// <summary>Gets the column names and types the returned table must contain.</summary>
    public IReadOnlyDictionary<string, Type> Columns { get; }
}
