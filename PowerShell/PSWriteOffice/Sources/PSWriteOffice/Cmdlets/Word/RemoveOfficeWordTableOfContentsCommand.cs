using System.Management.Automation;
using OfficeIMO.Word;
using PSWriteOffice.Services.Word;

namespace PSWriteOffice.Cmdlets.Word;

/// <summary>Removes the table of contents from a Word document.</summary>
/// <example>
///   <summary>Remove a table of contents from an opened document.</summary>
///   <code>$doc = Open-OfficeWord -Path .\Report.docx
/// $doc | Remove-OfficeWordTableOfContents -PassThru |
///     Save-OfficeWord -Path .\Report-NoToc.docx</code>
///   <para>Removes the TOC from an OfficeIMO document object and saves the changed document to a new file.</para>
/// </example>
/// <example>
///   <summary>Strip the contents before publishing to the wiki.</summary>
///   <code>Copy-Item -Path .\Guides\IT-Handbook.docx -Destination .\Wiki\IT-Handbook.docx
/// $doc = Open-OfficeWord -Path .\Wiki\IT-Handbook.docx
/// $doc | Remove-OfficeWordTableOfContents
/// Save-OfficeWord -Document $doc
/// Close-OfficeWord -Document $doc
/// Convert-OfficeDocument -Path .\Wiki\IT-Handbook.docx -To Markdown -OutputPath .\Wiki\it-handbook.md</code>
///   <para>Removes the table of contents from a copy of the handbook and converts it to Markdown, where the wiki builds its own navigation.</para>
/// </example>
[Cmdlet(VerbsCommon.Remove, "OfficeWordTableOfContents", DefaultParameterSetName = "Default", SupportsShouldProcess = true)]
[OutputType(typeof(WordDocument))]
public sealed class RemoveOfficeWordTableOfContentsCommand : PSCmdlet
{
    /// <summary>Document to modify when provided explicitly.</summary>
    [Parameter(ValueFromPipeline = true, ParameterSetName = "Default")]
    public WordDocument? Document { get; set; }

    /// <summary>Emit the document after removal.</summary>
    [Parameter]
    public SwitchParameter PassThru { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord()
    {
        var document = Document ?? WordDslContext.Require(this).Document;
        if (document == null)
        {
            throw new InvalidOperationException("Word document was not provided.");
        }

        if (document.TableOfContents != null)
        {
            if (!ShouldProcess("Word table of contents", "Remove")) return;
            document.TableOfContents.Remove();
        }

        if (PassThru.IsPresent)
        {
            WriteObject(document);
        }
    }
}
