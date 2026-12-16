using System.Management.Automation;
using OfficeIMO;
using OfficeIMO.Project;
using OfficeIMO.Project.Pdf;
using OfficeIMO.Workflows;
using PSWriteOffice.Services;

namespace PSWriteOffice.Cmdlets.Project;

/// <summary>Saves a project view as a PDF, HTML, Word, Excel or PowerPoint report.</summary>
/// <para>The file extension selects the format. PDF and HTML keep the drawn layout; Word, Excel and PowerPoint reports have editable tables.</para>
/// <example>
///   <summary>Save the same Gantt view as a PDF and as an editable Word report.</summary>
///   <code>$view = $project | Get-OfficeProjectView -Kind Gantt
/// $view | Export-OfficeProjectReport -Path ./delivery.pdf
/// $view | Export-OfficeProjectReport -Path ./delivery.docx</code>
/// </example>
/// <example>
///   <summary>Send the schedule in several formats.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>$project = Open-OfficeProject -Path .\Plans\Website.mpp -ReadOnly
/// $view = Get-OfficeProjectView -Document $project -Kind Gantt
/// foreach ($file in 'Gantt.pdf', 'Gantt.xlsx', 'Gantt.pptx') {
///     Export-OfficeProjectReport -View $view -Path (Join-Path .\Reports $file) -NoClobber -PassThru
/// }</code>
///   <para>Writes the same Gantt view as PDF, Excel and PowerPoint without replacing existing reports.</para>
/// </example>
[Cmdlet(VerbsData.Export, "OfficeProjectReport", SupportsShouldProcess = true, DefaultParameterSetName = "View")]
[OutputType(typeof(FileInfo))]
public sealed class ExportOfficeProjectReportCommand : PSCmdlet {
    /// <summary>Captured report from Get-OfficeProjectView.</summary>
    [Parameter(Mandatory = true, ValueFromPipeline = true, ParameterSetName = "View")]
    public ProjectView View { get; set; } = null!;

    /// <summary>PDF, HTML, DOCX, XLSX or PPTX destination filename.</summary>
    [Parameter(Mandatory = true, Position = 0)]
    public string Path { get; set; } = string.Empty;

    /// <summary>Refuse replacement of an existing destination.</summary>
    [Parameter]
    public SwitchParameter NoClobber { get; set; }

    /// <summary>Fail instead of saving when the report leaves project data out. By default the omissions are listed in -ReportVariable.</summary>
    [Parameter]
    public SwitchParameter FailOnLoss { get; set; }

    /// <summary>Variable that receives the conversion report.</summary>
    [Parameter]
    public string? ReportVariable { get; set; }

    /// <summary>Return the saved report file.</summary>
    [Parameter]
    public SwitchParameter PassThru { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        string path = OfficeFileCommandUtilities.ResolvePath(this, Path);
        if (!ShouldProcess(path, "Export project report")) return;
        if (!string.IsNullOrWhiteSpace(ReportVariable)) SessionState.PSVariable.Set(ReportVariable, null);
        OfficeConversionReport report = System.IO.Path.GetExtension(path).ToLowerInvariant() switch {
            ".pdf" => View.SaveAsPdf(path, Configure(new ProjectPdfExportOptions())),
            ".html" or ".htm" => View.SaveAsHtml(path, Configure(new ProjectHtmlExportOptions())),
            ".docx" => View.SaveAsWord(path, Configure(new ProjectWordExportOptions())),
            ".xlsx" => View.SaveAsExcel(path, Configure(new ProjectExcelExportOptions())),
            ".pptx" => View.SaveAsPowerPoint(path, Configure(new ProjectPowerPointExportOptions())),
            _ => throw new PSArgumentException("Choose a .pdf, .html, .docx, .xlsx or .pptx report destination.", nameof(Path))
        };
        if (!string.IsNullOrWhiteSpace(ReportVariable)) SessionState.PSVariable.Set(ReportVariable, report);
        if (PassThru.IsPresent) WriteObject(new FileInfo(path));
    }

    private T Configure<T>(T options) where T : OfficeOutputOptions {
        options.FileConflict = NoClobber.IsPresent ? OfficeFileConflictPolicy.Fail : OfficeFileConflictPolicy.Replace;
        options.LossPolicy = FailOnLoss.IsPresent ? OfficeLossPolicy.Fail : OfficeLossPolicy.Report;
        return options;
    }
}
