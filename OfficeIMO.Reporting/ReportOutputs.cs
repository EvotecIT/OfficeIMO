namespace OfficeIMO.Reporting;

/// <summary>Output profiles requested before binding report data.</summary>
[Flags]
public enum ReportOutputs {
    /// <summary>PDF using the paginated report.</summary>
    Pdf = 1,

    /// <summary>An Excel workbook with one sheet per evaluated dataset.</summary>
    TabularXlsx = 2,

    /// <summary>CSV export of an evaluated dataset selected by name.</summary>
    Csv = 4,
}
