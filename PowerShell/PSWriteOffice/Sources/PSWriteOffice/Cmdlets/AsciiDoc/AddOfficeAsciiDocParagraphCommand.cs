using System.Management.Automation;
using OfficeIMO.AsciiDoc;
using PSWriteOffice.Foundation;

namespace PSWriteOffice.Cmdlets.AsciiDoc;

/// <summary>Appends a paragraph to an AsciiDoc document. Text that would start another block, such as a heading marker, stays paragraph text.</summary>
/// <example><summary>Add a paragraph with inline markup.</summary>
/// <code>New-OfficeAsciiDoc -Path ./notes.adoc { AsciiDocParagraph 'Run *Install-Module* first.' }</code></example>
/// <example>
///   <summary>Write a review summary.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>New-OfficeAsciiDoc -Path ./review.adoc {
///     AsciiDocHeading 'Release review' -Level 2
///     AsciiDocParagraph 'The build passed.'
///     AsciiDocParagraph 'The operations team will review the rollout date.'
/// }</code>
///   <para>Writes two paragraphs under the review heading.</para>
/// </example>
[Cmdlet(VerbsCommon.Add, "OfficeAsciiDocParagraph", DefaultParameterSetName = "Context")]
[Alias("AsciiDocParagraph")]
[OutputType(typeof(void), typeof(AsciiDocBlock))]
public sealed class AddOfficeAsciiDocParagraphCommand : OfficeCmdlet {
    /// <summary>Paragraph text, with AsciiDoc inline markup.</summary>
    [Parameter(Mandatory = true, Position = 0), ValidateNotNullOrEmpty]
    public string Text { get; set; } = string.Empty;

    /// <summary>Document to change. Omission uses the document of the enclosing New-OfficeAsciiDoc or Open-OfficeAsciiDoc block.</summary>
    [Parameter(Mandatory = true, ValueFromPipeline = true, ParameterSetName = "Document"), ValidateNotNull]
    public AsciiDocDocument? Document { get; set; }

    /// <summary>Return the added paragraph block.</summary>
    [Parameter]
    public SwitchParameter PassThru { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        AsciiDocDocument document = ResolveDocument(Document);
        document.AddParagraph(Text);
        if (PassThru) WriteObject(document.Blocks.Last(block => block is not AsciiDocBlankLine));
    }
}
