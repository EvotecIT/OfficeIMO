using System.Management.Automation;
using OfficeIMO.AsciiDoc;
using PSWriteOffice.Foundation;

namespace PSWriteOffice.Cmdlets.AsciiDoc;

/// <summary>Parses AsciiDoc files or source text into OfficeIMO's document model, with parser diagnostics on <c>Diagnostics</c>; a content block on a file saves it when the block ends.</summary>
/// <example><summary>Open a document and list its headings.</summary>
/// <code>$document = Open-OfficeAsciiDoc -Path ./guide.adoc
/// $document.Blocks | Where-Object { $_.GetType().Name -eq 'AsciiDocHeading' }
/// $document | Close-OfficeAsciiDoc</code></example>
/// <example><summary>Append a paragraph and save the file in one block.</summary>
/// <code>Open-OfficeAsciiDoc -Path ./guide.adoc { AsciiDocParagraph 'Reviewed.' }</code></example>
[Cmdlet(VerbsCommon.Open, "OfficeAsciiDoc", DefaultParameterSetName = "Path", SupportsShouldProcess = true)]
[OutputType(typeof(AsciiDocDocument), typeof(FileInfo))]
public sealed class OpenOfficeAsciiDocCommand : OfficeLifecycleCmdlet<AsciiDocDocument> {
    /// <summary>AsciiDoc files, with FileSystem wildcard expansion.</summary>
    [Parameter(Mandatory = true, Position = 0, ParameterSetName = "Path")]
    [SupportsWildcards, ValidateNotNullOrEmpty]
    public string[] Path { get; set; } = Array.Empty<string>();

    /// <summary>Literal AsciiDoc files; accepts FileInfo.FullName and provider PSPath from the pipeline.</summary>
    [Parameter(Mandatory = true, ValueFromPipeline = true, ValueFromPipelineByPropertyName = true, ParameterSetName = "LiteralPath")]
    [Alias("PSPath", "FullName"), ValidateNotNullOrEmpty]
    public string[] LiteralPath { get; set; } = Array.Empty<string>();

    /// <summary>AsciiDoc source text. The document has no file, so it opens without a content block.</summary>
    [Parameter(Mandatory = true, ParameterSetName = "Text"), AllowEmptyString]
    public string Text { get; set; } = string.Empty;

    /// <summary>An optional editing block for a file; the file is saved when it ends. Omission returns the live document.</summary>
    [Parameter(ParameterSetName = "Path", Position = 1)]
    [Parameter(ParameterSetName = "LiteralPath", Position = 0)]
    [ValidateNotNull]
    public override ScriptBlock? Content { get => base.Content; set => base.Content = value; }

    /// <summary>Return the saved file after a completed editing block.</summary>
    [Parameter(ParameterSetName = "Path")]
    [Parameter(ParameterSetName = "LiteralPath")]
    public override SwitchParameter PassThru { get => base.PassThru; set => base.PassThru = value; }

    /// <summary>Accept content the editing block's save reports as lost.</summary>
    [Parameter(ParameterSetName = "Path")]
    [Parameter(ParameterSetName = "LiteralPath")]
    public override SwitchParameter AllowLoss { get => base.AllowLoss; set => base.AllowLoss = value; }

    /// <summary>Open the saved file after a completed editing block.</summary>
    [Parameter(ParameterSetName = "Path")]
    [Parameter(ParameterSetName = "LiteralPath")]
    public override SwitchParameter Show { get => base.Show; set => base.Show = value; }

    /// <summary>Load options, or a hashtable of their properties: parser settings, limits and encoding.</summary>
    [Parameter, OfficeOptionsTransformation(typeof(AsciiDocLoadOptions)), ValidateNotNull]
    public AsciiDocLoadOptions? LoadOptions { get; set; }

    /// <summary>Save options for the editing block, or a hashtable of their properties.</summary>
    [Parameter(ParameterSetName = "Path")]
    [Parameter(ParameterSetName = "LiteralPath")]
    [OfficeOptionsTransformation(typeof(AsciiDocSaveOptions)), ValidateNotNull]
    public AsciiDocSaveOptions? SaveOptions { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        if (ParameterSetName == "Text") { WriteObject(AsciiDocDocument.Parse(Text, LoadOptions)); return; }
        bool literal = ParameterSetName == "LiteralPath";
        foreach (string path in literal ? LiteralPath : Path) {
            foreach (string input in OfficePath.ResolveInput(SessionState, path, literal)) {
                RunDocument(input, isNew: false, force: false,
                    source => AsciiDocDocument.Load(source!, LoadOptions),
                    (document, stage, allowLoss) => document.Save(stage, AsciiDocCommandOptions.Save(SaveOptions, allowLoss)),
                    saveOptions: SaveOptions);
            }
        }
    }
}
