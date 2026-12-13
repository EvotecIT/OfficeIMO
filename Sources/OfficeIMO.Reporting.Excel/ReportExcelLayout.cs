namespace OfficeIMO.Reporting.Excel;

/// <summary>What the workbook contains.</summary>
public enum ReportExcelLayout {
    /// <summary>One worksheet per dataset with its rows as a table, ready to sort, filter and calculate with.</summary>
    Data,

    /// <summary>One worksheet per report page, with editable cells placed like the printed page.</summary>
    Pages
}
