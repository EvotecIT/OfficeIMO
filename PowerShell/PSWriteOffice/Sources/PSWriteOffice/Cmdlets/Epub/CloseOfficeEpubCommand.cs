using System.Management.Automation;
using OfficeIMO.Epub;

namespace PSWriteOffice.Cmdlets.Epub;

/// <summary>Completes an EPUB publication's lifecycle without saving.</summary>
/// <example><summary>Close a live publication after an explicit save.</summary>
/// <code>Close-OfficeEpub -Document $book</code></example>
/// <example>
///   <summary>Read chapter titles and close.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>$book = Open-OfficeEpub -Path .\Library\Policies.epub
/// Get-OfficeEpubChapter -Document $book | Select-Object Order, Title
/// Close-OfficeEpub -Document $book</code>
///   <para>Lists the chapters of a book and releases it.</para>
/// </example>
[Cmdlet(VerbsCommon.Close, "OfficeEpub", DefaultParameterSetName = "Document")]
[OutputType(typeof(void))]
public sealed class CloseOfficeEpubCommand : PSCmdlet {
    /// <summary>Live publication to close without saving.</summary>
    [Parameter(Mandatory = true, ValueFromPipeline = true, ParameterSetName = "Document"), ValidateNotNull]
    public EpubPublication Document { get; set; } = null!;

    /// <inheritdoc />
    protected override void ProcessRecord() => Document.Dispose();
}
