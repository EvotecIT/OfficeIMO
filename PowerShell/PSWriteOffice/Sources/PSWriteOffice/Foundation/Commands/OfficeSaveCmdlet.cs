using System.Management.Automation;
using System.Runtime.ExceptionServices;
using OfficeIMO;

namespace PSWriteOffice.Foundation;

/// <summary>
/// The output rule of every Save-Office command: nothing by default, the saved file with -PassThru, and the save report in the
/// variable named by -ReportVariable. Content a save leaves out is always named, in the error of a refused save or in a warning.
/// </summary>
public abstract class OfficeSaveCmdlet : OfficeCmdlet {
    private const int MaximumNamedLosses = 5;
    private readonly List<OfficeConversionReport?> _reports = new();

    /// <summary>
    /// Name of a variable that receives the save report, without the dollar sign. It is set in the scope that calls the command and
    /// holds the report itself for one document, or an array in pipeline order for several. A save refused because it would lose
    /// content also stores its report, and a save that fails for another reason sets it to $null. Nothing is stored with -WhatIf.
    /// </summary>
    [Parameter, ValidateNotNullOrEmpty]
    public string? ReportVariable { get; set; }

    /// <summary>Return the saved file as a FileInfo. The command writes nothing to the pipeline without this switch.</summary>
    [Parameter]
    public SwitchParameter PassThru { get; set; }

    /// <summary>Refuse to replace an existing file. Without it the save replaces the file.</summary>
    [Parameter]
    public SwitchParameter NoClobber { get; set; }

    /// <summary>Apply explicit switches to a private copy, retaining the supplied policies for omitted switches.</summary>
    private protected void ApplySavePolicies(OfficeOutputOptions options, OfficeOutputOptions? supplied) {
        var bound = MyInvocation.BoundParameters;
        if (OfficeSwitch.Get(bound, nameof(NoClobber)) is bool refuse)
            options.FileConflict = refuse ? OfficeFileConflictPolicy.Fail : OfficeFileConflictPolicy.Replace;
        if (OfficeSwitch.Get(bound, "AllowLoss") is bool allow)
            options.LossPolicy = allow ? OfficeLossPolicy.Report : OfficeLossPolicy.Fail;
        else if (supplied == null)
            options.LossPolicy = OfficeLossPolicy.Fail;
    }

    /// <summary>Resolve an explicit path or use the file the document was created for or opened from.</summary>
    private protected string SavePath(string? path, string? associatedPath) =>
        path != null ? ResolveOutputPath(path) : associatedPath ?? throw new PSArgumentException("Supply -Path for a document without an associated file.");

    /// <summary>Saves one document after ShouldProcess and applies the shared output rule.</summary>
    /// <param name="destination">Resolved destination path.</param>
    /// <param name="action">What ShouldProcess describes.</param>
    /// <param name="save">Saves the document and returns its report.</param>
    /// <param name="saved">Runs after a successful save, before the file is returned.</param>
    protected void SaveDocument(string destination, string action, Func<OfficeConversionReport> save, Action? saved = null) {
        if (!ShouldProcess(destination, action)) return;
        int stored = _reports.Count;
        try {
            if (NoClobber.IsPresent && (File.Exists(destination) || Directory.Exists(destination)))
                throw new IOException("'" + destination + "' already exists. Leave out -NoClobber to replace it.");
            OfficeConversionReport report = save();
            destination = report.OutputPath ?? destination;
            StoreReport(report);
            if (report.HasLoss) WriteWarning(LossWarning(destination, report) + " Use -ReportVariable to keep the full report.");
            saved?.Invoke();
        } catch (PipelineStoppedException) { throw; }
        catch (OfficeConversionException refused) {
            StoreReport(refused.Report);
            SaveFailed(new OfficeConversionException("'" + destination + "' was not saved, because the save would lose content. " + Losses(refused.Report)
                + (GetType().GetProperty("AllowLoss") == null ? "" : " Use -AllowLoss to save without it, or -ReportVariable to inspect the full report."),
                refused.Report, refused), destination);
            return;
        } catch (Exception error) {
            // A save that fails without a report keeps its place in the pipeline order as $null.
            if (_reports.Count == stored) StoreReport(null);
            SaveFailed(error, destination);
            return;
        }
        // Outside the try: an error of the next command in the pipeline is not a failed save.
        if (PassThru.IsPresent) WriteObject(new FileInfo(destination));
    }

    /// <summary>Reports a failed save. By default later documents on the pipeline are still saved.</summary>
    protected virtual void SaveFailed(Exception error, string destination) => ItemError(error, "native-save-failed", destination);

    /// <summary>Stops the command at the failed save, for commands whose callers catch it without -ErrorAction Stop.</summary>
    private protected static void Rethrow(Exception error) => ExceptionDispatchInfo.Capture(error).Throw();

    /// <summary>Adds a report to the variable the caller named.</summary>
    private protected void StoreReport(OfficeConversionReport? report) {
        if (ReportVariable == null) return;
        _reports.Add(report);
        SessionState.PSVariable.Set(ReportVariable, _reports.Count == 1 ? report : _reports.ToArray());
    }

    /// <summary>Names the content a completed save left out.</summary>
    internal static string LossWarning(string path, OfficeConversionReport report) => "Saved '" + path + "' without some content. " + Losses(report);

    private static string Losses(OfficeConversionReport report) {
        string[] messages = report.Diagnostics.Where(diagnostic => diagnostic.LossKind != OfficeConversionLossKind.None)
            .GroupBy(diagnostic => diagnostic.Message, StringComparer.Ordinal)
            .Select(kind => kind.Count() == 1 ? kind.Key : kind.Key + " (" + kind.Count() + " times)").ToArray();
        string named = string.Join(" ", messages.Take(MaximumNamedLosses));
        return messages.Length > MaximumNamedLosses ? named + " And " + (messages.Length - MaximumNamedLosses) + " more." : named;
    }
}
