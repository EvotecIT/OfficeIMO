using System.Management.Automation;
using OfficeIMO.AsciiDoc;
using PSWriteOffice.Foundation;

namespace PSWriteOffice.Cmdlets.AsciiDoc;

/// <summary>Closes a live AsciiDoc document without saving it.</summary>
/// <example><summary>Close a document after reading it.</summary>
/// <code>$document = Open-OfficeAsciiDoc -Path ./notes.adoc
/// $document.Blocks.Count
/// $document | Close-OfficeAsciiDoc</code></example>
/// <example>
///   <summary>Close the selected document.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>Close-OfficeAsciiDoc -Document $document</code>
///   <para>Closes the object returned by Open-OfficeAsciiDoc.</para>
/// </example>
[Cmdlet(VerbsCommon.Close, "OfficeAsciiDoc", DefaultParameterSetName = "Document", SupportsShouldProcess = true)]
[OutputType(typeof(void))]
public sealed class CloseOfficeAsciiDocCommand : OfficeCmdlet {
    /// <summary>Document to close.</summary>
    [Parameter(ParameterSetName = "Document", Mandatory = true, ValueFromPipeline = true), ValidateNotNull]
    public AsciiDocDocument Document { get; set; } = null!;

    /// <inheritdoc />
    protected override void ProcessRecord() {
        if (!ShouldProcess(Document.FilePath ?? "Unsaved AsciiDoc document", "Close AsciiDoc document without saving")) return;
        Document.Dispose();
    }
}
