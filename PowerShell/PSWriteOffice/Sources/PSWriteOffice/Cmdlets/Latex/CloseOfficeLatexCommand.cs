using System.Management.Automation;
using OfficeIMO.Latex;
using PSWriteOffice.Foundation;

namespace PSWriteOffice.Cmdlets.Latex;

/// <summary>Closes a live LaTeX document without saving it.</summary>
/// <example><summary>Close a document after reading it.</summary>
/// <code>$document = Open-OfficeLatex -Path ./paper.tex
/// $document.Diagnostics
/// $document | Close-OfficeLatex</code></example>
/// <example>
///   <summary>Close the selected document.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>Close-OfficeLatex -Document $document</code>
///   <para>Closes the object returned by Open-OfficeLatex.</para>
/// </example>
[Cmdlet(VerbsCommon.Close, "OfficeLatex", DefaultParameterSetName = "Document", SupportsShouldProcess = true)]
[OutputType(typeof(void))]
public sealed class CloseOfficeLatexCommand : OfficeCmdlet {
    /// <summary>Document to close.</summary>
    [Parameter(ParameterSetName = "Document", Mandatory = true, ValueFromPipeline = true), ValidateNotNull]
    public LatexDocument Document { get; set; } = null!;

    /// <inheritdoc />
    protected override void ProcessRecord() {
        if (!ShouldProcess(Document.FilePath ?? "Unsaved LaTeX document", "Close LaTeX document without saving")) return;
        Document.Dispose();
    }
}
