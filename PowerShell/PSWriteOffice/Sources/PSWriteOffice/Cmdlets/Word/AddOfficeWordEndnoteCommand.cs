using System.Management.Automation;
using OfficeIMO.Word;
using PSWriteOffice.Services.Word;

namespace PSWriteOffice.Cmdlets.Word;

/// <summary>Adds an endnote reference to a Word paragraph.</summary>
/// <example>
///   <summary>Add an endnote inside the Word DSL.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>Add-OfficeWordParagraph -Text 'Appendix reference' { Add-OfficeWordEndnote -Text 'Full calculation appears in the appendix.' }</code>
///   <para>Creates an endnote reference on the current paragraph.</para>
/// </example>
/// <example>
///   <summary>Reference standards in a security policy.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>New-OfficeWord -Path .\Policies\Remote-Access.docx {
///     WordHeading 'Remote access policy'
///     WordParagraph {
///         WordText 'All remote sessions require multi-factor authentication.'
///         WordEndnote 'ISO/IEC 27001:2022, control 8.5.'
///     }
///     WordParagraph {
///         WordText 'Session logs are kept for 400 days.'
///         WordEndnote 'Records retention schedule RR-12.'
///     }
/// }</code>
///   <para>Keeps the policy text clean by moving each standard reference to the endnotes.</para>
/// </example>
[Cmdlet(VerbsCommon.Add, "OfficeWordEndnote", DefaultParameterSetName = "Default")]
[OutputType(typeof(WordParagraph))]
[Alias("WordEndnote") ]
public sealed class AddOfficeWordEndnoteCommand : PSCmdlet
{
    /// <summary>Endnote text.</summary>
    [Parameter(Mandatory = true, Position = 0, ParameterSetName = "Default")]
    public string Text { get; set; } = string.Empty;

    /// <summary>Paragraph to receive the endnote reference.</summary>
    [Parameter(ValueFromPipeline = true)]
    public WordParagraph? Paragraph { get; set; }

    /// <summary>Emit the created endnote paragraph.</summary>
    [Parameter]
    public SwitchParameter PassThru { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord()
    {
        if (string.IsNullOrWhiteSpace(Text))
        {
            throw new PSArgumentException("Endnote text cannot be empty.", nameof(Text));
        }

        var paragraph = ResolveParagraph();
        var note = paragraph.AddEndnote(Text.Trim()).Paragraph;

        if (PassThru.IsPresent)
        {
            WriteObject(note);
        }
    }

    private WordParagraph ResolveParagraph()
    {
        if (Paragraph != null)
        {
            return Paragraph;
        }

        var context = WordDslContext.Require(this);
        return context.CurrentParagraph ?? context.RequireParagraphHost().AddParagraph();
    }
}
