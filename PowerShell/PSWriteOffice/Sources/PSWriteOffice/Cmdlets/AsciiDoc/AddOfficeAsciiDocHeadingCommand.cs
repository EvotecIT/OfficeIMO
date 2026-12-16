using System.Management.Automation;
using OfficeIMO.AsciiDoc;
using PSWriteOffice.Foundation;

namespace PSWriteOffice.Cmdlets.AsciiDoc;

/// <summary>Appends a section heading to an AsciiDoc document.</summary>
/// <example><summary>Add a heading inside a content block.</summary>
/// <code>New-OfficeAsciiDoc -Path ./notes.adoc { AsciiDocHeading 'Install' -Level 2 }</code></example>
[Cmdlet(VerbsCommon.Add, "OfficeAsciiDocHeading", DefaultParameterSetName = "Context")]
[Alias("AsciiDocHeading")]
[OutputType(typeof(void), typeof(AsciiDocBlock))]
public sealed class AddOfficeAsciiDocHeadingCommand : OfficeCmdlet {
    /// <summary>Heading text, with AsciiDoc inline markup.</summary>
    [Parameter(Mandatory = true, Position = 0), ValidateNotNullOrEmpty]
    public string Text { get; set; } = string.Empty;

    /// <summary>Section level from 1 to 5. Defaults to 1.</summary>
    [Parameter, ValidateRange(1, 5)]
    public int Level { get; set; } = 1;

    /// <summary>Document to change. Omission uses the document of the enclosing New-OfficeAsciiDoc or Open-OfficeAsciiDoc block.</summary>
    [Parameter(Mandatory = true, ValueFromPipeline = true, ParameterSetName = "Document"), ValidateNotNull]
    public AsciiDocDocument? Document { get; set; }

    /// <summary>Return the added heading block.</summary>
    [Parameter]
    public SwitchParameter PassThru { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        AsciiDocDocument document = ResolveDocument(Document);
        document.AddHeading(Level, Text);
        if (PassThru) WriteObject(document.Blocks.Last(block => block is not AsciiDocBlankLine));
    }
}
