using System.Management.Automation;
using OfficeIMO.Latex;
using PSWriteOffice.Foundation;

namespace PSWriteOffice.Cmdlets.Latex;

/// <summary>Saves an OfficeIMO LaTeX document.</summary>
/// <example>
///   <summary>Load and save a canonical LaTeX document.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>$document = Open-OfficeLatex -Path .\Article.tex
/// $document | Save-OfficeLatex -Path .\Article-normalized.tex -Mode Canonical</code>
/// </example>
/// <example>
///   <summary>Write a canonical copy for review.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>$doc = Open-OfficeLatex -Path .\paper.tex
/// Save-OfficeLatex -Document $doc -Path .\review\paper.tex -Mode Canonical -LineEnding LF -PassThru</code>
///   <para>Saves a normalized copy next to the source with LF line endings.</para>
/// </example>
[Cmdlet(VerbsData.Save, "OfficeLatex", SupportsShouldProcess = true, DefaultParameterSetName = "Document")]
[OutputType(typeof(FileInfo))]
public sealed class SaveOfficeLatexCommand : OfficeSaveCmdlet
{
    /// <summary>LaTeX document to save.</summary>
    [Parameter(Mandatory = true, ValueFromPipeline = true, ParameterSetName = "Document")]
    public LatexDocument Document { get; set; } = null!;

    /// <summary>Destination path.</summary>
    [Parameter(Mandatory = true, Position = 0)]
    public string Path { get; set; } = string.Empty;

    /// <summary>Save options, or a hashtable of their properties. Parameters given explicitly override them.</summary>
    [Parameter, OfficeOptionsTransformation(typeof(LatexSaveOptions)), ValidateNotNull]
    public LatexSaveOptions? SaveOptions { get; set; }

    /// <summary>Writer mode. Preserve retains unchanged source; Canonical normalizes output.</summary>
    [Parameter]
    public LatexWriterMode? Mode { get; set; }

    /// <summary>Canonical line ending: LF, CRLF, or CR. Omit it to retain the source preference.</summary>
    [Parameter]
    public OfficeLineEnding? LineEnding { get; set; }

    /// <summary>Accept the content loss the save reports. Without it, a save that would lose content is refused.</summary>
    [Parameter]
    public SwitchParameter AllowLoss { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        SaveDocument(ResolveOutputPath(Path), "Save LaTeX document", () => Document.Save(ResolveOutputPath(Path), BuildOptions()));
    }

    /// <inheritdoc />
    protected override void SaveFailed(Exception error, string destination) => Rethrow(error);

    private LatexSaveOptions BuildOptions() {
        var options = SaveOptions?.Clone() ?? new LatexSaveOptions { Mode = LatexWriterMode.Preserve, NewLine = null };
        ApplySavePolicies(options, SaveOptions);
        if (Mode.HasValue) options.Mode = Mode.Value;
        if (LineEnding.HasValue) options.NewLine = OfficeLineEndingUtilities.ToText(LineEnding.Value);
        return options;
    }
}
