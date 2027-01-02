using System.Management.Automation;
using OfficeIMO;
using OfficeIMO.Excel;
using OfficeIMO.PowerPoint;
using OfficeIMO.Word;
using PSWriteOffice.Foundation;
using PSWriteOffice.Services;

namespace PSWriteOffice.Cmdlets.Conversion;

/// <summary>Combines two people's changes to copies of the same Word, Excel or PowerPoint file.</summary>
/// <para>The command compares both files with the version they started from and writes one file with the changes of both.
/// When both changed the same paragraph, cell or shape, nothing is written and the error lists every such place; the
/// conflicts are also in the TargetObject of the error. To join different documents one after another, use
/// Merge-OfficeDocument.</para>
/// <example>
///   <summary>Combine two edited copies of a contract.</summary>
///   <code>Merge-OfficeDocumentChange -AncestorPath ./Contract.docx -Path ./Contract-Anna.docx -IncomingPath ./Contract-Ben.docx -OutputPath ./Contract-Merged.docx -PassThru</code>
/// </example>
/// <example>
///   <summary>List the cells two people changed differently.</summary>
///   <code>try { Merge-OfficeDocumentChange ./Budget.xlsx ./Budget-Anna.xlsx ./Budget-Ben.xlsx -OutputPath ./Budget-Merged.xlsx }
/// catch { $_.TargetObject | Format-Table Location, Ancestor, Local, Incoming }</code>
/// </example>
[Cmdlet(VerbsData.Merge, "OfficeDocumentChange", SupportsShouldProcess = true)]
[OutputType(typeof(FileInfo))]
public sealed class MergeOfficeDocumentChangeCommand : OfficeCmdlet, IDisposable {
    private readonly CancellationTokenSource _cancel = new();

    /// <summary>The version both copies started from.</summary>
    [Parameter(Mandatory = true, Position = 0), ValidateNotNullOrEmpty]
    public string AncestorPath { get; set; } = string.Empty;

    /// <summary>Your changed copy. The result is this file with the other changes added.</summary>
    [Parameter(Mandatory = true, Position = 1), ValidateNotNullOrEmpty]
    public string Path { get; set; } = string.Empty;

    /// <summary>The other changed copy.</summary>
    [Parameter(Mandatory = true, Position = 2), ValidateNotNullOrEmpty]
    public string IncomingPath { get; set; } = string.Empty;

    /// <summary>File to write, with the extension of the three inputs. It must differ from them.</summary>
    [Parameter(Mandatory = true), ValidateNotNullOrEmpty]
    public string OutputPath { get; set; } = string.Empty;

    /// <summary>Refuse to replace an existing file at OutputPath. Without it the command replaces the file.</summary>
    [Parameter]
    public SwitchParameter NoClobber { get; set; }

    /// <summary>Emit the saved file.</summary>
    [Parameter]
    public SwitchParameter PassThru { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        string[] inputs = new[] { AncestorPath, Path, IncomingPath }.Select(path => OfficePath.ResolveInput(SessionState, path, literal: true)[0]).ToArray();
        string output = ResolveOutputPath(OutputPath), extension = System.IO.Path.GetExtension(output);
        foreach (string input in inputs) {
            if (!extension.Equals(System.IO.Path.GetExtension(input), StringComparison.OrdinalIgnoreCase)) throw new PSArgumentException("The three inputs and OutputPath must have the same extension.");
            if (OfficePath.AreEquivalent(input, output)) throw new PSArgumentException("OutputPath must differ from the three inputs.");
        }
        OfficePath.ValidateDestination(output, NoClobber.IsPresent);
        if (!ShouldProcess(output, "Combine changes")) return;
        try {
            switch (extension.ToLowerInvariant()) {
                case ".docx" or ".docm" or ".dotx" or ".dotm":
                    Run(path => WordDocument.Load(path, new WordLoadOptions { AccessMode = OfficeDocumentAccessMode.ReadOnly }),
                        (local, ancestor, incoming) => local.MergeChanges(ancestor, incoming, _cancel.Token), (merged, path) => merged.Save(path));
                    break;
                case ".xlsx" or ".xlsm" or ".xltx" or ".xltm":
                    Run(path => ExcelDocument.Load(path, new ExcelLoadOptions { AccessMode = OfficeDocumentAccessMode.ReadOnly }),
                        (local, ancestor, incoming) => local.MergeChanges(ancestor, incoming, _cancel.Token), (merged, path) => merged.Save(path));
                    break;
                case ".pptx" or ".pptm" or ".potx" or ".potm" or ".ppsx" or ".ppsm":
                    Run(path => PowerPointDocument.Load(path, new PowerPointLoadOptions { AccessMode = OfficeDocumentAccessMode.ReadOnly }),
                        (local, ancestor, incoming) => local.MergeChanges(ancestor, incoming, _cancel.Token), (merged, path) => merged.Save(path));
                    break;
                default:
                    throw new PSNotSupportedException("Changes can be combined in Open XML Word, Excel and PowerPoint files.");
            }
        } catch (OfficeMergeConflictException exception) {
            ThrowTerminatingError(OfficeError.Create(exception, "merge-conflict", exception.Conflicts, ErrorCategory.InvalidData));
        }
        if (PassThru.IsPresent) WriteObject(new FileInfo(output));

        void Run<TDocument>(Func<string, TDocument> load, Func<TDocument, TDocument, TDocument, TDocument> merge, Action<TDocument, string> save) where TDocument : IDisposable {
            using TDocument ancestor = load(inputs[0]), local = load(inputs[1]), incoming = load(inputs[2]);
            using TDocument merged = merge(local, ancestor, incoming);
            OfficeFile.WriteViaPath(output, temporary => save(merged, temporary), NoClobber.IsPresent ? OfficeFileConflictPolicy.Fail : OfficeFileConflictPolicy.Replace);
        }
    }

    /// <inheritdoc />
    protected override void StopProcessing() => _cancel.Cancel();
    /// <inheritdoc />
    protected override void EndProcessing() => _cancel.Dispose();
    /// <summary>Releases this command-owned cancellation source.</summary>
    public void Dispose() => _cancel.Dispose();
}
