using System.Management.Automation;
using OfficeIMO;
using OfficeIMO.Jupyter;
using OfficeIMO.Jupyter.Import;
using PSWriteOffice.Foundation;

namespace PSWriteOffice.Cmdlets.Jupyter;

/// <summary>Opens a Jupyter notebook or imports a saved notebook source into the editable model; a content block on a .ipynb file saves it when the block ends.</summary>
/// <para>Notebook cells remain inert. Close the returned document after using its source-backed values. Imported sources require an explicit .ipynb destination when saving, so they open without a content block.</para>
/// <example><summary>Open a native notebook and inspect code cells.</summary><code>
/// $notebook = Open-OfficeJupyter -LiteralPath ./lab.ipynb
/// $notebook | Get-OfficeJupyterCell -Kind Code
/// $notebook | Close-OfficeJupyter
/// </code></example>
/// <example><summary>Append a cell and save the notebook in one block.</summary><code>
/// Open-OfficeJupyter -Path ./lab.ipynb {
///     JupyterCell -Kind Markdown -Source 'Reviewed.'
/// }
/// </code></example>
/// <example><summary>Import a Jupytext script with a matching saved-output companion.</summary><code>
/// Open-OfficeJupyter -LiteralPath ./lab.py -Format JupytextPercent -CompanionPath ./lab.ipynb -FailOnLoss
/// </code></example>
/// <inputType type="System.String">A path string binds to Path and accepts FileSystem wildcards.</inputType>
/// <inputType type="System.IO.FileInfo">A file from Get-Item supplies FullName to LiteralPath.</inputType>
[Cmdlet(VerbsCommon.Open, "OfficeJupyter", DefaultParameterSetName = "Path", SupportsShouldProcess = true)]
[OutputType(typeof(JupyterDocument), typeof(FileInfo))]
public sealed class OpenOfficeJupyterCommand : OfficeLifecycleCmdlet<JupyterDocument> {
    /// <summary>An optional editing block for a .ipynb file; the notebook is saved when it ends. Omission returns the live notebook.</summary>
    [Parameter(ParameterSetName = "Path", Position = 1)]
    [Parameter(ParameterSetName = "LiteralPath", Position = 1)]
    [ValidateNotNull]
    public override ScriptBlock? Content { get => base.Content; set => base.Content = value; }

    /// <summary>Return the saved file after a completed editing block.</summary>
    [Parameter]
    public override SwitchParameter PassThru { get => base.PassThru; set => base.PassThru = value; }

    /// <summary>Accept loss reported when the editing block's notebook is saved.</summary>
    [Parameter]
    public override SwitchParameter AllowLoss { get => base.AllowLoss; set => base.AllowLoss = value; }

    /// <summary>Open the saved file after a completed editing block.</summary>
    [Parameter]
    public override SwitchParameter Show { get => base.Show; set => base.Show = value; }

    /// <summary>Notebook path with FileSystem wildcard expansion.</summary>
    [Parameter(Mandatory = true, Position = 0, ValueFromPipeline = true, ParameterSetName = "Path")]
    [SupportsWildcards, ValidateNotNullOrEmpty]
    public string Path { get; set; } = string.Empty;

    /// <summary>Literal notebook path, including FileInfo.FullName or provider PSPath from a pipeline.</summary>
    [Parameter(Mandatory = true, ValueFromPipelineByPropertyName = true, ParameterSetName = "LiteralPath")]
    [Alias("FullName", "PSPath"), ValidateNotNullOrEmpty]
    public string LiteralPath { get; set; } = string.Empty;

    /// <summary>Explicit import profile for ambiguous source extensions. Omission uses native .ipynb or an unambiguous import extension.</summary>
    [Parameter]
    public JupyterImportFormat? Format { get; set; }

    /// <summary>Literal path to a Jupyter notebook whose saved outputs may be matched to a Jupytext script.</summary>
    [Parameter, ValidateNotNullOrEmpty]
    public string? CompanionPath { get; set; }

    /// <summary>Exact notebook identifier within a Deepnote project.</summary>
    [Parameter, ValidateNotNullOrEmpty]
    public string? DeepnoteNotebookId { get; set; }

    /// <summary>Optional language override for Jupytext percent comment markers.</summary>
    [Parameter, ValidateNotNullOrEmpty]
    public string? ScriptLanguage { get; set; }

    /// <summary>Resource limits for the input and companion files. Accepts a hashtable. RequireValidStructure checks native and companion notebook structure for nbformat 4 only.</summary>
    [Parameter, OfficeOptionsTransformation(typeof(JupyterLoadOptions)), ValidateNotNull]
    public JupyterLoadOptions? LoadOptions { get; set; }

    /// <summary>Reject source findings that describe fidelity loss.</summary>
    [Parameter]
    public SwitchParameter FailOnLoss { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        bool literal = ParameterSetName == "LiteralPath";
        IReadOnlyList<string> paths = OfficePath.ResolveInputs(this, new[] { literal ? LiteralPath : Path }, literal);
        string? companion = CompanionPath == null ? null : OfficePath.ResolveInput(SessionState, CompanionPath, literal: true)[0];
        foreach (string path in paths) {
            try {
                JupyterImportFormat? profile = Format;
                if (profile == null && JupyterImporter.TryGetFormatFromPath(path, out var inferred)) profile = inferred;
                if (profile == null) {
                    if (!string.Equals(System.IO.Path.GetExtension(path), ".ipynb", StringComparison.OrdinalIgnoreCase))
                        throw new PSArgumentException("Specify -Format for this notebook source.");
                    if (companion != null || ScriptLanguage != null || DeepnoteNotebookId != null)
                        throw new PSArgumentException("CompanionPath, ScriptLanguage and DeepnoteNotebookId require their matching import profiles.");
                } else if (Content != null) {
                    throw new PSArgumentException("A content block saves the notebook to its .ipynb file. Open an imported source without a block and save it with Save-OfficeJupyter -Path.");
                }
                RunDocument(path, isNew: false, force: false, source => Load(source!, profile, companion),
                    (document, stage, allowLoss) => document.Save(stage, new JupyterSaveOptions {
                        LossPolicy = allowLoss ? OfficeLossPolicy.Report : OfficeLossPolicy.Fail
                    }));
            } catch (Exception error) when (Content == null && error is not (OperationCanceledException or PipelineStoppedException or ActionPreferenceStopException)) {
                // Without a block each input fails on its own; a block failure stops the command and leaves the file unchanged.
                WriteError(OfficeError.Create(error, "notebook-open-failed", path));
            }
        }
    }

    private JupyterDocument Load(string path, JupyterImportFormat? profile, string? companion) {
        JupyterDocument notebook = profile is { } selected ? Import(path, selected, companion) : JupyterDocument.Load(path, LoadOptions);
        try {
            if (FailOnLoss)
                new OfficeConversionReport(path, "Jupyter Notebook", diagnostics: notebook.Diagnostics).ThrowIfLoss();
            return notebook;
        } catch {
            notebook.Dispose();
            throw;
        }
    }

    private JupyterDocument Import(string path, JupyterImportFormat profile, string? companion) {
        if (companion != null && profile != JupyterImportFormat.JupytextPercent)
            throw new PSArgumentException("CompanionPath requires the JupytextPercent profile.", nameof(CompanionPath));
        using JupyterDocument? paired = companion == null ? null : JupyterDocument.Load(companion, LoadOptions);
        var options = new JupyterImportOptions {
            Limits = LoadOptions ?? JupyterLoadOptions.UntrustedDefaults,
            PairedNotebook = paired,
            DeepnoteNotebookId = DeepnoteNotebookId,
            ScriptLanguage = ScriptLanguage
        };
        return JupyterImporter.Load(path, profile, options);
    }
}
