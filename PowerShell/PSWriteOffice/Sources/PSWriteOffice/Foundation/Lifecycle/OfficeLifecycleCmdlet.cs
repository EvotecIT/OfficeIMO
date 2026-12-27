using System.Management.Automation;
using OfficeIMO;

namespace PSWriteOffice.Foundation;

/// <summary>Provides the New-/Open- content-block contract without adding content-item confirmation.</summary>
/// <remarks>Concrete lifecycle commands declare SupportsShouldProcess and their format-specific input sets.</remarks>
public abstract class OfficeLifecycleCmdlet<TDocument> : OfficeCmdlet, IDisposable where TDocument : class, IDisposable {
    private readonly CancellationTokenSource _stop = new();
    /// <summary>Gets or sets a content block; omission returns the live document.</summary>
    public virtual ScriptBlock? Content { get; set; }
    /// <summary>Gets or sets whether a completed content block returns the saved FileInfo.</summary>
    public virtual SwitchParameter PassThru { get; set; }
    /// <summary>Gets or sets whether native-save loss is explicitly accepted.</summary>
    public virtual SwitchParameter AllowLoss { get; set; }
    /// <summary>Gets or sets whether the saved file opens in the system default application.</summary>
    public virtual SwitchParameter Show { get; set; }

    /// <summary>Creates/loads a live document or runs and atomically publishes a content block on the pipeline thread.</summary>
    /// <param name="path">The provider path. A path is optional only for a new live document.</param>
    /// <param name="isNew">Whether the operation creates a document instead of opening an existing input.</param>
    /// <param name="force">Whether New may replace an existing file.</param>
    /// <param name="factory">Creates an in-memory/new staged document or loads without autosave.</param>
    /// <param name="save">Saves natively to the private path, honoring AllowLoss and returning any save diagnostics.</param>
    /// <param name="sourcePath">Optional separate input for an Open block that saves an output copy.</param>
    /// <param name="saveOptions">The save settings the caller supplied: FileConflict Fail or Rename applies to the published file, and LossPolicy Report accepts losses.</param>
    /// <param name="saveRefusesLoss">Whether the save itself throws for a loss it must not accept, so that a loss in its report is an accepted one.</param>
    protected void RunDocument(string? path, bool isNew, bool force, Func<string?, TDocument> factory,
        Func<TDocument, string, bool, OfficeConversionReport?> save, string? sourcePath = null, OfficeOutputOptions? saveOptions = null, bool saveRefusesLoss = false) {
        OfficeFileConflictPolicy conflict = saveOptions is { FileConflict: OfficeFileConflictPolicy.Fail or OfficeFileConflictPolicy.Rename }
            ? saveOptions.FileConflict : isNew && !force ? OfficeFileConflictPolicy.Fail : OfficeFileConflictPolicy.Replace;
        bool allowLoss = OfficeSwitch.Get(MyInvocation.BoundParameters, nameof(AllowLoss)) ?? (saveOptions?.LossPolicy == OfficeLossPolicy.Report);
        string? resolved = null;
        try {
            if (path != null) resolved = ResolveOutputPath(path);
            if ((!isNew || Content != null) && resolved == null) throw new ArgumentException("A path is required when opening a document or using a content block.");
            if (Content == null && (PassThru || Show)) throw new ArgumentException("PassThru and Show require a content block; without a block the live document is returned.");
            if (resolved != null) {
                if (!isNew && !File.Exists(sourcePath ?? resolved)) throw new FileNotFoundException("The input does not exist.", sourcePath ?? resolved);
                OfficePath.ValidateDestination(resolved, conflict == OfficeFileConflictPolicy.Fail);
            }
        } catch (ArgumentException error) { InvalidArgument(error, path); return; }
        // Opening a live document and editing in memory have no filesystem effect.
        if (Content == null) {
            TDocument live = factory(sourcePath ?? resolved);
            if (isNew && resolved != null) OfficeUnsavedNewDocuments.Track(live, resolved);
            WriteObject(live);
            return;
        }
        if (!ShouldProcess(resolved!, isNew ? "Create document" : "Save document")) return;
        try {
            OfficeContentSave saved = OfficeContentLifecycle.Run(resolved!, isNew, conflict, allowLoss,
                p => factory(p), document => InvokeContent(document),
                (document, stage, loss) => OfficeContentLifecycle.SaveStage(saveOptions, () => save(document, stage, loss)), _stop.Token, error => ThrowTerminatingError(OfficeError.NativeSave(error, resolved)), sourcePath, saveRefusesLoss);
            if (saved.Report is { HasLoss: true } report) WriteWarning(OfficeSaveCmdlet.LossWarning(saved.File.FullName, report));
            if (Show) OfficeShow.Open(saved.File.FullName);
            if (PassThru) WriteObject(saved.File);
        } catch (PipelineStoppedException) { throw; }
        catch (OperationCanceledException) when (_stop.IsCancellationRequested) { throw new PipelineStoppedException(); }
        // Block failures propagate unchanged; never turn a terminating authoring error into a success result.
    }
    /// <summary>Runs the content block on the pipeline thread; formats can enter their native authoring scope here.</summary>
    protected virtual void InvokeContent(TDocument document) => Content!.Invoke();
    /// <summary>Releases the lifecycle cancellation source after the command finishes.</summary>
    public void Dispose() => _stop.Dispose();
    /// <inheritdoc />
    protected override void StopProcessing() => _stop.Cancel();
}
