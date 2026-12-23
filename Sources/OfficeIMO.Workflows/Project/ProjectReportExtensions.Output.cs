#pragma warning disable RS0026 // The required path or stream keeps the save overloads unambiguous.
using OfficeIMO.Core.Internal;
using System.Text;
using OfficeIMO.Excel;
using OfficeIMO.PowerPoint;
using OfficeIMO.Project;
using OfficeIMO.Word;

namespace OfficeIMO.Workflows;

/// <summary>Exports Project reports to Word, Excel, PowerPoint, HTML and images. PDF export is in OfficeIMO.Project.Pdf.</summary>
public static partial class ProjectReportExtensions {
    /// <summary>Creates a Word document with chart pages and editable tables. Dispose it when finished.</summary>
    public static WordDocument ToWord(this ProjectView view, ProjectWordExportOptions? options = null, CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => WordOutput(view, options).Create(out report, cancellationToken));

    /// <summary>Creates a Word document with chart pages and editable tables. Also returns the conversion report.</summary>
    internal static WordDocument ToWord(this ProjectView view, ProjectWordExportOptions? options, out OfficeConversionReport report, CancellationToken cancellationToken = default) =>
        WordOutput(view, options).Create(out report, cancellationToken);

    /// <summary>Creates a Word document with chart pages and editable tables. The work runs on the thread pool and returns the result with its report.</summary>
    public static Task<OfficeConversionResult<WordDocument>> ToWordAsync(this ProjectView view, ProjectWordExportOptions? options = null, CancellationToken cancellationToken = default) =>
        WordOutput(view, options).CreateAsync(cancellationToken);

    /// <summary>Saves the report to a Word file and returns the conversion report.</summary>
    public static OfficeConversionReport SaveAsWord(this ProjectView view, string path, ProjectWordExportOptions? options = null, CancellationToken cancellationToken = default) =>
        WordOutput(view, options).Save(path, cancellationToken);

    /// <summary>Writes the report to a stream, which stays open, and returns the conversion report.</summary>
    public static OfficeConversionReport SaveAsWord(this ProjectView view, Stream stream, ProjectWordExportOptions? options = null, CancellationToken cancellationToken = default) =>
        WordOutput(view, options).Save(stream, cancellationToken);

    /// <summary>Asynchronously saves the report to a Word file and returns the conversion report.</summary>
    public static Task<OfficeConversionReport> SaveAsWordAsync(this ProjectView view, string path, ProjectWordExportOptions? options = null, CancellationToken cancellationToken = default) =>
        WordOutput(view, options).SaveAsync(path, cancellationToken);

    /// <summary>Asynchronously writes the report to a stream, which stays open, and returns the conversion report.</summary>
    public static Task<OfficeConversionReport> SaveAsWordAsync(this ProjectView view, Stream stream, ProjectWordExportOptions? options = null, CancellationToken cancellationToken = default) =>
        WordOutput(view, options).SaveAsync(stream, cancellationToken);

    /// <summary>Creates a presentation with chart slides and editable table slides. Dispose it when finished.</summary>
    public static PowerPointDocument ToPowerPoint(this ProjectView view, ProjectPowerPointExportOptions? options = null, CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => PowerPointOutput(view, options).Create(out report, cancellationToken));

    /// <summary>Creates a presentation with chart slides and editable table slides. Also returns the conversion report.</summary>
    internal static PowerPointDocument ToPowerPoint(this ProjectView view, ProjectPowerPointExportOptions? options, out OfficeConversionReport report, CancellationToken cancellationToken = default) =>
        PowerPointOutput(view, options).Create(out report, cancellationToken);

    /// <summary>Creates a presentation with chart slides and editable table slides. The work runs on the thread pool and returns the result with its report.</summary>
    public static Task<OfficeConversionResult<PowerPointDocument>> ToPowerPointAsync(this ProjectView view, ProjectPowerPointExportOptions? options = null, CancellationToken cancellationToken = default) =>
        PowerPointOutput(view, options).CreateAsync(cancellationToken);

    /// <summary>Saves the report to a PowerPoint file and returns the conversion report.</summary>
    public static OfficeConversionReport SaveAsPowerPoint(this ProjectView view, string path, ProjectPowerPointExportOptions? options = null, CancellationToken cancellationToken = default) =>
        PowerPointOutput(view, options).Save(path, cancellationToken);

    /// <summary>Writes the report to a stream, which stays open, and returns the conversion report.</summary>
    public static OfficeConversionReport SaveAsPowerPoint(this ProjectView view, Stream stream, ProjectPowerPointExportOptions? options = null, CancellationToken cancellationToken = default) =>
        PowerPointOutput(view, options).Save(stream, cancellationToken);

    /// <summary>Asynchronously saves the report to a PowerPoint file and returns the conversion report.</summary>
    public static Task<OfficeConversionReport> SaveAsPowerPointAsync(this ProjectView view, string path, ProjectPowerPointExportOptions? options = null, CancellationToken cancellationToken = default) =>
        PowerPointOutput(view, options).SaveAsync(path, cancellationToken);

    /// <summary>Asynchronously writes the report to a stream, which stays open, and returns the conversion report.</summary>
    public static Task<OfficeConversionReport> SaveAsPowerPointAsync(this ProjectView view, Stream stream, ProjectPowerPointExportOptions? options = null, CancellationToken cancellationToken = default) =>
        PowerPointOutput(view, options).SaveAsync(stream, cancellationToken);

    /// <summary>Creates a workbook with the report values in typed cells. Dispose it when finished.</summary>
    public static ExcelDocument ToExcel(this ProjectView view, ProjectExcelExportOptions? options = null, CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => ExcelOutput(view, options).Create(out report, cancellationToken));

    /// <summary>Creates a workbook with the report values in typed cells. Also returns the conversion report.</summary>
    internal static ExcelDocument ToExcel(this ProjectView view, ProjectExcelExportOptions? options, out OfficeConversionReport report, CancellationToken cancellationToken = default) =>
        ExcelOutput(view, options).Create(out report, cancellationToken);

    /// <summary>Creates a workbook with the report values in typed cells. The work runs on the thread pool and returns the result with its report.</summary>
    public static Task<OfficeConversionResult<ExcelDocument>> ToExcelAsync(this ProjectView view, ProjectExcelExportOptions? options = null, CancellationToken cancellationToken = default) =>
        ExcelOutput(view, options).CreateAsync(cancellationToken);

    /// <summary>Saves the report to an Excel file and returns the conversion report.</summary>
    public static OfficeConversionReport SaveAsExcel(this ProjectView view, string path, ProjectExcelExportOptions? options = null, CancellationToken cancellationToken = default) =>
        ExcelOutput(view, options).Save(path, cancellationToken);

    /// <summary>Writes the report to a stream, which stays open, and returns the conversion report.</summary>
    public static OfficeConversionReport SaveAsExcel(this ProjectView view, Stream stream, ProjectExcelExportOptions? options = null, CancellationToken cancellationToken = default) =>
        ExcelOutput(view, options).Save(stream, cancellationToken);

    /// <summary>Asynchronously saves the report to an Excel file and returns the conversion report.</summary>
    public static Task<OfficeConversionReport> SaveAsExcelAsync(this ProjectView view, string path, ProjectExcelExportOptions? options = null, CancellationToken cancellationToken = default) =>
        ExcelOutput(view, options).SaveAsync(path, cancellationToken);

    /// <summary>Asynchronously writes the report to a stream, which stays open, and returns the conversion report.</summary>
    public static Task<OfficeConversionReport> SaveAsExcelAsync(this ProjectView view, Stream stream, ProjectExcelExportOptions? options = null, CancellationToken cancellationToken = default) =>
        ExcelOutput(view, options).SaveAsync(stream, cancellationToken);

    /// <summary>Creates a self-contained, responsive HTML page with printable charts and accessible data tables.</summary>
    public static string ToHtml(this ProjectView view, ProjectHtmlExportOptions? options = null, CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => HtmlOutput(view, options).Create(out report, cancellationToken));

    /// <summary>Creates a self-contained, responsive HTML page with printable charts and accessible data tables. Also returns the conversion report.</summary>
    internal static string ToHtml(this ProjectView view, ProjectHtmlExportOptions? options, out OfficeConversionReport report, CancellationToken cancellationToken = default) =>
        HtmlOutput(view, options).Create(out report, cancellationToken);

    /// <summary>Creates a self-contained, responsive HTML page with printable charts and accessible data tables. The work runs on the thread pool and returns the result with its report.</summary>
    public static Task<OfficeConversionResult<string>> ToHtmlAsync(this ProjectView view, ProjectHtmlExportOptions? options = null, CancellationToken cancellationToken = default) =>
        HtmlOutput(view, options).CreateAsync(cancellationToken);

    /// <summary>Saves the report to an HTML file and returns the conversion report.</summary>
    public static OfficeConversionReport SaveAsHtml(this ProjectView view, string path, ProjectHtmlExportOptions? options = null, CancellationToken cancellationToken = default) =>
        HtmlOutput(view, options).Save(path, cancellationToken);

    /// <summary>Writes the report to a stream, which stays open, and returns the conversion report.</summary>
    public static OfficeConversionReport SaveAsHtml(this ProjectView view, Stream stream, ProjectHtmlExportOptions? options = null, CancellationToken cancellationToken = default) =>
        HtmlOutput(view, options).Save(stream, cancellationToken);

    /// <summary>Asynchronously saves the report to an HTML file and returns the conversion report.</summary>
    public static Task<OfficeConversionReport> SaveAsHtmlAsync(this ProjectView view, string path, ProjectHtmlExportOptions? options = null, CancellationToken cancellationToken = default) =>
        HtmlOutput(view, options).SaveAsync(path, cancellationToken);

    /// <summary>Asynchronously writes the report to a stream, which stays open, and returns the conversion report.</summary>
    public static Task<OfficeConversionReport> SaveAsHtmlAsync(this ProjectView view, Stream stream, ProjectHtmlExportOptions? options = null, CancellationToken cancellationToken = default) =>
        HtmlOutput(view, options).SaveAsync(stream, cancellationToken);

    private static ProjectExportOutput<WordDocument> WordOutput(ProjectView view, ProjectWordExportOptions? options) {
        ArgumentNullException.ThrowIfNull(view);
        ProjectWordExportOptions effective = (options ?? new ProjectWordExportOptions()).Clone();
        effective.Validate();
        return new ProjectExportOutput<WordDocument>("Word", view.Rows.Count, view.Report.Diagnostics, effective,
            (findings, token) => CreateWord(view, effective, findings, token), document => document.ToBytes());
    }

    private static ProjectExportOutput<PowerPointDocument> PowerPointOutput(ProjectView view, ProjectPowerPointExportOptions? options) {
        ArgumentNullException.ThrowIfNull(view);
        ProjectPowerPointExportOptions effective = (options ?? new ProjectPowerPointExportOptions()).Clone();
        effective.Validate();
        return new ProjectExportOutput<PowerPointDocument>("PowerPoint", view.Rows.Count, view.Report.Diagnostics, effective,
            (findings, token) => CreatePowerPoint(view, effective, findings, token), document => document.ToBytes());
    }

    private static ProjectExportOutput<ExcelDocument> ExcelOutput(ProjectView view, ProjectExcelExportOptions? options) {
        ArgumentNullException.ThrowIfNull(view);
        ProjectExcelExportOptions effective = (options ?? new ProjectExcelExportOptions()).Clone();
        effective.Validate();
        return new ProjectExportOutput<ExcelDocument>("Excel", view.Rows.Count, view.Report.Diagnostics, effective,
            (_, token) => CreateExcel(view, effective, token), document => document.ToBytes());
    }

    private static ProjectExportOutput<string> HtmlOutput(ProjectView view, ProjectHtmlExportOptions? options) {
        ArgumentNullException.ThrowIfNull(view);
        ProjectHtmlExportOptions effective = (options ?? new ProjectHtmlExportOptions()).Clone();
        effective.Validate();
        return new ProjectExportOutput<string>("Html", view.Rows.Count, view.Report.Diagnostics, effective,
            (_, token) => CreateHtml(view, effective, token), html => new UTF8Encoding(false).GetBytes(html));
    }
}
