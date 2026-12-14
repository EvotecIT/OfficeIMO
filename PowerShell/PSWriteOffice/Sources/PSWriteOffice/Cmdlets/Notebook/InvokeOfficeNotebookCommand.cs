using System.Management.Automation;
using System.Runtime.InteropServices;
using OfficeIMO.Core.Internal;
using OfficeIMO.Jupyter;
using OfficeIMO.Jupyter.PowerShell;
using PSWriteOffice.Foundation;

namespace PSWriteOffice.Cmdlets.Notebook;

/// <summary>Runs selected PowerShell notebook cells in one persistent session and records their outputs.</summary>
/// <para>Run notebooks whose code you trust. Cells run under your account in a new runspace of the current PowerShell process, so they share its environment variables, process current directory and loaded assemblies but not its variables or functions. Use -Isolation Process or -PowerShellPath to run them in a separate PowerShell process instead. The returned report contains the updated live notebook. Close the notebook when you finish using it.</para>
/// <para>Use -WhatIf to preview execution and any requested save. Use -Confirm to ask before running the notebook.</para>
/// <example><summary>Run PowerShell cells and save a separate notebook.</summary><code>
/// $report = Invoke-OfficeNotebook -LiteralPath ./lab.ipynb -OutputPath ./executed.ipynb -NoClobber
/// if ($null -ne $report) {
///     try {
///         $report.Cells
///     } finally {
///         $report.Notebook | Close-OfficeNotebook
///     }
/// }
/// </code></example>
/// <example><summary>Preview execution and ask for confirmation before running.</summary><code>
/// Invoke-OfficeNotebook -LiteralPath ./lab.ipynb -OutputPath ./reviewed.ipynb -WhatIf
/// $report = Invoke-OfficeNotebook -LiteralPath ./lab.ipynb -OutputPath ./reviewed.ipynb -Confirm
/// if ($null -ne $report) {
///     $report.Notebook | Close-OfficeNotebook
/// }
/// </code></example>
/// <example><summary>Run two selected cells in a live notebook.</summary><code>
/// $notebook | Invoke-OfficeNotebook -CellIndex 1, 3 -TimeoutSeconds 15
/// </code></example>
/// <example><summary>Run the cells in Windows PowerShell as a separate process.</summary><code>
/// $report = Invoke-OfficeNotebook -LiteralPath ./lab.ipynb -PowerShellPath "$env:SystemRoot\System32\WindowsPowerShell\v1.0\powershell.exe"
/// if ($null -ne $report) {
///     $report.Notebook | Close-OfficeNotebook
/// }
/// </code></example>
/// <inputType type="System.String">A path string binds to Path.</inputType>
/// <inputType type="System.IO.FileInfo">A file from Get-Item supplies FullName to LiteralPath.</inputType>
/// <inputType type="OfficeIMO.Jupyter.JupyterDocument">An open notebook binds to Document.</inputType>
[Cmdlet(VerbsLifecycle.Invoke, "OfficeNotebook", DefaultParameterSetName = "Path", SupportsShouldProcess = true)]
[OutputType(typeof(JupyterExecutionReport), typeof(JupyterExecutionEvent))]
public sealed class InvokeOfficeNotebookCommand : AsyncPSCmdlet {
    private bool _outputWritten;

    /// <summary>Path to one native .ipynb notebook. FileSystem wildcards must resolve to a single file.</summary>
    [Parameter(Mandatory = true, Position = 0, ValueFromPipeline = true, ParameterSetName = "Path")]
    [SupportsWildcards, ValidateNotNullOrEmpty]
    public string Path { get; set; } = string.Empty;

    /// <summary>Literal .ipynb path, including a FileInfo.FullName or provider PSPath from the pipeline.</summary>
    [Parameter(Mandatory = true, ValueFromPipelineByPropertyName = true, ParameterSetName = "LiteralPath")]
    [Alias("FullName", "PSPath"), ValidateNotNullOrEmpty]
    public string LiteralPath { get; set; } = string.Empty;

    /// <summary>Live notebook to update with the execution results.</summary>
    [Parameter(Mandatory = true, ValueFromPipeline = true, ParameterSetName = "Document"), ValidateNotNull]
    public JupyterDocument Document { get; set; } = null!;

    /// <summary>Cell positions, starting at 1. Selected PowerShell cells run in notebook order.</summary>
    [Parameter, ValidateNotNullOrEmpty, ValidateRange(1, int.MaxValue)]
    public int[]? CellIndex { get; set; }

    /// <summary>Maximum seconds per cell. The default is 60. Set to 0 to run without a per-cell timeout.</summary>
    [Parameter, ValidateRange(0, 2_147_483)]
    public int TimeoutSeconds { get; set; } = 60;

    /// <summary>Continue after PowerShell cell errors. A timeout or lost session ends the notebook session.</summary>
    [Parameter]
    public SwitchParameter ContinueOnError { get; set; }

    /// <summary>Run cells without a declared cell or notebook language as PowerShell.</summary>
    [Parameter]
    public SwitchParameter IncludeUnspecifiedLanguage { get; set; }

    /// <summary>Where cells run. Runspace, the default, uses a new runspace in this PowerShell process.
    /// A timeout ends the notebook session. A cell blocked in a call that PowerShell cannot interrupt may continue running.
    /// Process starts a separate PowerShell. A timeout or Ctrl+C requests its termination, with best-effort cleanup of child processes.
    /// Choose Process for cells that change process-wide state or can block in calls PowerShell cannot stop.</summary>
    [Parameter]
    public PowerShellJupyterIsolation Isolation { get; set; }

    /// <summary>Literal path to the PowerShell executable for a separate process. Supplying the path implies -Isolation Process when -Isolation is omitted. Explicit -Isolation Runspace rejects the path. The default uses the installed executable for this host when available.</summary>
    [Parameter, ValidateNotNullOrEmpty]
    public string? PowerShellPath { get; set; }

    /// <summary>Initial working directory. The default uses the notebook's directory when available. With -Isolation Runspace it sets only the PowerShell location; .NET calls with relative paths still resolve from the process current directory, so use absolute paths or -Isolation Process for those.</summary>
    [Parameter, ValidateNotNullOrEmpty]
    public string? WorkingDirectory { get; set; }

    /// <summary>Write live output records to the pipeline before the final execution report.</summary>
    [Parameter]
    public SwitchParameter StreamOutput { get; set; }

    /// <summary>Atomically save the executed notebook to this .ipynb path, including any partial results reported after a cell error or timeout. Use this parameter with one notebook per invocation. Cells execute before the save. Malformed fields such as invalid root metadata can make the save fail even with -AllowLoss, after any cell side effects. A failed save prevents the final report. For path inputs, omit -OutputPath to get the live notebook and its results in the report, then repair invalid fields before saving.</summary>
    [Parameter, ValidateNotNullOrEmpty]
    public string? OutputPath { get; set; }

    /// <summary>Refuse to replace an existing output file. Requires -OutputPath.</summary>
    [Parameter]
    public SwitchParameter NoClobber { get; set; }

    /// <summary>Accept loss reported when normalizing imported content for the .ipynb output. Requires -OutputPath.</summary>
    [Parameter]
    public SwitchParameter AllowLoss { get; set; }

    /// <inheritdoc />
    protected override async Task ProcessRecordAsync() {
        string? input = null;
        bool explicitIsolation = MyInvocation.BoundParameters.ContainsKey(nameof(Isolation));
        if (explicitIsolation && Isolation == PowerShellJupyterIsolation.Runspace && PowerShellPath != null)
            throw new PSArgumentException("-PowerShellPath starts a separate process. Remove it or use -Isolation Process.");
        if (ParameterSetName != "Document") {
            bool literal = ParameterSetName == "LiteralPath";
            IReadOnlyList<string> paths = OfficePath.ResolveInputs(this, new[] { literal ? LiteralPath : Path }, literal);
            if (paths.Count == 0) return;
            if (paths.Count != 1) throw new PSArgumentException("Select exactly one notebook per path.");
            input = paths[0];
            if (!string.Equals(System.IO.Path.GetExtension(input), ".ipynb", StringComparison.OrdinalIgnoreCase))
                throw new PSArgumentException("Use Open-OfficeNotebook to import non-.ipynb sources before running them.");
        }

        string? destination = OutputPath == null ? null : OfficePath.ResolveOutput(SessionState, OutputPath, directory: false);
        if (destination != null) {
            NotebookCmdletPaths.RequireJupyterDestination(destination);
            if (_outputWritten) throw new PSArgumentException("Use -OutputPath with one notebook per invocation.");
        } else if (NoClobber || AllowLoss) {
            throw new PSArgumentException("-NoClobber and -AllowLoss require -OutputPath.");
        }

        string notebookName = input ?? Document.FilePath ?? "live notebook";
        string target = destination == null ? notebookName : notebookName + " and save to " + destination;
        if (!ShouldProcess(target, "Execute PowerShell notebook cells")) return;

        JupyterDocument? owned = null;
        try {
            if (destination != null) OfficePath.ValidateDestination(destination, NoClobber.IsPresent);
            PowerShellJupyterSessionOptions sessionOptions = CaptureSessionOptions(input ?? Document.FilePath);
            if (input != null)
                owned = await JupyterDocument.LoadAsync(input, cancellationToken: CancelToken).ConfigureAwait(false);
            JupyterDocument notebook = owned ?? Document;
            var executionOptions = new JupyterExecutionOptions {
                CellIndices = CellIndex?.Select(position => position - 1).ToArray(),
                CellTimeout = TimeoutSeconds == 0 ? null : TimeSpan.FromSeconds(TimeoutSeconds),
                ContinueOnError = ContinueOnError.IsPresent,
                IncludeUnspecifiedLanguage = IncludeUnspecifiedLanguage.IsPresent,
                OutputReceived = StreamOutput.IsPresent ? item => WriteObject(item) : null
            };
            using var session = await PowerShellJupyterSession.StartAsync(sessionOptions, CancelToken).ConfigureAwait(false);
            JupyterExecutionReport report = await session.ExecuteAsync(notebook, executionOptions, CancelToken).ConfigureAwait(false);
            if (destination != null) {
                await notebook.SaveAsync(destination, new JupyterSaveOptions {
                    LossPolicy = AllowLoss.IsPresent ? OfficeLossPolicy.Report : OfficeLossPolicy.Fail,
                    FileConflict = NoClobber.IsPresent ? OfficeFileConflictPolicy.Fail : OfficeFileConflictPolicy.Replace
                }, CancelToken).ConfigureAwait(false);
                _outputWritten = true;
            }
            WriteObject(report);
            owned = null;
        } catch (Exception error) when (error is not (OperationCanceledException or PipelineStoppedException or ActionPreferenceStopException)) {
            WriteError(OfficeError.Create(error, "notebook-execution-failed", notebookName));
        } finally {
            owned?.Dispose();
        }
    }

    private PowerShellJupyterSessionOptions CaptureSessionOptions(string? sourcePath) {
        PowerShellJupyterIsolation isolation = MyInvocation.BoundParameters.ContainsKey(nameof(Isolation)) ? Isolation
            : PowerShellPath == null ? PowerShellJupyterIsolation.Runspace : PowerShellJupyterIsolation.Process;
        string? executable = isolation == PowerShellJupyterIsolation.Runspace ? null
            : PowerShellPath == null ? GetHostExecutable() : OfficePath.ResolveInput(SessionState, PowerShellPath, literal: true)[0];
        string? notebookDirectory = sourcePath == null ? null : System.IO.Path.GetDirectoryName(sourcePath);
        string? directory = WorkingDirectory == null
            ? (Directory.Exists(notebookDirectory) ? notebookDirectory : SessionState.Path.CurrentFileSystemLocation.ProviderPath)
            : OfficePath.ResolveOutput(SessionState, WorkingDirectory, directory: true);
        return new PowerShellJupyterSessionOptions { Isolation = isolation, ExecutablePath = executable, WorkingDirectory = directory };
    }

    private string? GetHostExecutable() {
        if (SessionState.PSVariable.GetValue("PSHOME") is not string home) return null;
#if FRAMEWORK
        const string name = "powershell.exe";
#else
        string name = RuntimeInformation.IsOSPlatform(OSPlatform.Windows) ? "pwsh.exe" : "pwsh";
#endif
        string path = System.IO.Path.Combine(home, name);
        return File.Exists(path) ? path : null;
    }
}
