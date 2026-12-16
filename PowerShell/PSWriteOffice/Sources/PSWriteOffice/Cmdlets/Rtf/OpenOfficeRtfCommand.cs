using System.Management.Automation;
using OfficeIMO;
using OfficeIMO.Rtf;
using PSWriteOffice.Foundation;

namespace PSWriteOffice.Cmdlets.Rtf;

/// <summary>Reads RTF files or RTF text into documents that keep their original source, embedded payloads and diagnostics; a content block on a file saves it when the block ends.</summary>
/// <para>RTF saves keep going when something in the original file can't be kept and name it in a warning.</para>
/// <example><summary>Open a document and read its paragraphs.</summary><code>$rtf = Open-OfficeRtf -Path .\Contract.rtf
/// $rtf.Paragraphs | ForEach-Object { $_.ToPlainText() }
/// Close-OfficeRtf -Document $rtf</code></example>
/// <example><summary>Append a paragraph and save the file in one block.</summary><code>Open-OfficeRtf -Path .\Notes.rtf {
///     RtfParagraph 'Reviewed.' -Italic
/// }</code></example>
/// <example><summary>Open a file from outside with the untrusted limits.</summary><code>$rtf = Open-OfficeRtf -LiteralPath .\upload.rtf -Untrusted</code></example>
[Cmdlet(VerbsCommon.Open, "OfficeRtf", DefaultParameterSetName = "Path", SupportsShouldProcess = true)]
[OutputType(typeof(RtfDocument), typeof(FileInfo))]
public sealed class OpenOfficeRtfCommand : OfficeLifecycleCmdlet<RtfDocument> {
    /// <summary>RTF files, with FileSystem wildcard expansion.</summary>
    [Parameter(ParameterSetName = "Path", Mandatory = true, Position = 0, ValueFromPipeline = true)]
    [SupportsWildcards, ValidateNotNullOrEmpty]
    public string[] Path { get; set; } = Array.Empty<string>();

    /// <summary>Literal RTF files; accepts FileInfo.FullName and provider PSPath from the pipeline.</summary>
    [Parameter(ParameterSetName = "LiteralPath", Mandatory = true, ValueFromPipelineByPropertyName = true)]
    [Alias("PSPath", "FullName"), ValidateNotNullOrEmpty]
    public string[] LiteralPath { get; set; } = Array.Empty<string>();

    /// <summary>RTF text to read. The document has no file, so it opens without a content block.</summary>
    [Parameter(ParameterSetName = "Text", Mandatory = true)]
    [ValidateNotNull]
    public string? Text { get; set; }

    /// <summary>An optional editing block for a file; the file is saved when it ends. Omission returns the live document.</summary>
    [Parameter(ParameterSetName = "Path", Position = 1)]
    [Parameter(ParameterSetName = "LiteralPath", Position = 1)]
    [ValidateNotNull]
    public override ScriptBlock? Content { get => base.Content; set => base.Content = value; }

    /// <summary>Return the saved file after a completed editing block.</summary>
    [Parameter(ParameterSetName = "Path")]
    [Parameter(ParameterSetName = "LiteralPath")]
    public override SwitchParameter PassThru { get => base.PassThru; set => base.PassThru = value; }

    /// <summary>Open the saved file after a completed editing block.</summary>
    [Parameter(ParameterSetName = "Path")]
    [Parameter(ParameterSetName = "LiteralPath")]
    public override SwitchParameter Show { get => base.Show; set => base.Show = value; }

    /// <summary>Load options, or a hashtable of their properties: resource limits, embedded objects and hyperlink policy.</summary>
    [Parameter, OfficeOptionsTransformation(typeof(RtfLoadOptions)), ValidateNotNull]
    public RtfLoadOptions? LoadOptions { get; set; }

    /// <summary>Use the engine's untrusted limits, for files from outside. Use -LoadOptions instead to set the limits yourself.</summary>
    [Parameter]
    public SwitchParameter Untrusted { get; set; }

    /// <summary>Save options for the editing block, or a hashtable of their properties.</summary>
    [Parameter(ParameterSetName = "Path")]
    [Parameter(ParameterSetName = "LiteralPath")]
    [OfficeOptionsTransformation(typeof(RtfSaveOptions)), ValidateNotNull]
    public RtfSaveOptions? SaveOptions { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        if (Untrusted.IsPresent && LoadOptions != null) {
            InvalidArgument(new PSArgumentException("Use either -Untrusted or -LoadOptions."), LoadOptions);
            return;
        }
        RtfLoadOptions? options = Untrusted.IsPresent ? RtfLoadOptions.UntrustedDefaults : LoadOptions;
        if (Text != null) { WriteObject(RtfDocument.Parse(Text, options)); return; }
        bool literal = ParameterSetName == "LiteralPath";
        foreach (string path in literal ? LiteralPath : Path) {
            foreach (string input in OfficePath.ResolveInput(SessionState, path, literal)) {
                RunDocument(input, isNew: false, force: false,
                    source => RtfDocument.Load(source!, options),
                    (document, stage, _) => document.Save(stage, SaveOptions?.Clone()),
                    saveOptions: SaveOptions);
            }
        }
    }
}
