namespace OfficeIMO.Workflows;

// The settings the Word and PowerPoint Project reports share.
internal interface IProjectOfficeReportOptions {
    bool IncludeCharts { get; }
    bool IncludeDataTables { get; }
    ProjectImageExportOptions Images { get; }
    System.Globalization.CultureInfo? Culture { get; }
}
