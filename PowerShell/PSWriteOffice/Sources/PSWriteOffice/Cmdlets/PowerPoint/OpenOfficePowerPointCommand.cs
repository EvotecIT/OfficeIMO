using System.Management.Automation;
using System.Security;
using OfficeIMO.PowerPoint;
using PSWriteOffice.Foundation;
using PSWriteOffice.Services.PowerPoint;

namespace PSWriteOffice.Cmdlets.PowerPoint;

/// <summary>Opens a presentation for explicit editing, or atomically saves a completed content block.</summary>
/// <para>Opening preserves the document's theme and encryption. Without a block, the returned document stays open until Close-OfficePowerPoint. A failed block leaves the source unchanged.</para>
/// <example>
///   <summary>Open a deck without interpreting brackets as wildcards.</summary>
///   <code>$deck = Open-OfficePowerPoint -LiteralPath './Review[final].pptx'
/// Save-OfficePowerPoint -Document $deck -Path ./Review.pptx
/// Close-OfficePowerPoint -Document $deck</code>
/// </example>
/// <example>
///   <summary>Update the fiscal year in every deck in a folder.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>Get-ChildItem -Path .\Decks -Filter *.pptx | ForEach-Object {
///     Open-OfficePowerPoint -LiteralPath $_.FullName {
///         Update-OfficePowerPointText -Pattern 'FY2025' -Replacement 'FY2026' -SimpleMatch -IncludeNotes
///     }
/// }</code>
///   <para>Opens each presentation by its literal path and replaces the old fiscal year in slides and speaker notes.</para>
/// </example>
[Cmdlet(VerbsCommon.Open, "OfficePowerPoint", DefaultParameterSetName = PathSet, SupportsShouldProcess = true)]
[OutputType(typeof(PowerPointDocument), ParameterSetName = new[] { PathSet, LiteralPathSet })]
[OutputType(typeof(FileInfo), ParameterSetName = new[] { PathContentSet, LiteralPathContentSet })]
public sealed class OpenOfficePowerPointCommand : OfficeLifecycleCmdlet<PowerPointDocument> {
    private const string PathSet = "Path";
    private const string LiteralPathSet = "LiteralPath";
    private const string PathContentSet = "PathContent";
    private const string LiteralPathContentSet = "LiteralPathContent";

    /// <summary>An authoring block; the presentation is saved only after the block completes.</summary>
    [Parameter(Mandatory = true, ParameterSetName = PathContentSet, Position = 1)]
    [Parameter(Mandatory = true, ParameterSetName = LiteralPathContentSet, Position = 1)]
    [ValidateNotNull]
    public override ScriptBlock? Content { get => base.Content; set => base.Content = value; }

    /// <summary>Emit the FileInfo after a completed authoring block.</summary>
    [Parameter(ParameterSetName = PathContentSet)]
    [Parameter(ParameterSetName = LiteralPathContentSet)]
    public override SwitchParameter PassThru { get => base.PassThru; set => base.PassThru = value; }

    /// <summary>Explicitly accept native-save loss for an authoring block; overrides SaveOptions.</summary>
    [Parameter(ParameterSetName = PathContentSet)]
    [Parameter(ParameterSetName = LiteralPathContentSet)]
    public override SwitchParameter AllowLoss { get => base.AllowLoss; set => base.AllowLoss = value; }

    /// <summary>Open the saved document after a completed authoring block.</summary>
    [Parameter(ParameterSetName = PathContentSet)]
    [Parameter(ParameterSetName = LiteralPathContentSet)]
    public override SwitchParameter Show { get => base.Show; set => base.Show = value; }

    /// <summary>Native save options or a hashtable, applied when a completed authoring block is saved.</summary>
    [Parameter(ParameterSetName = PathContentSet)]
    [Parameter(ParameterSetName = LiteralPathContentSet)]
    [OfficeOptionsTransformation(typeof(PowerPointSaveOptions)), ValidateNotNull]
    public PowerPointSaveOptions? SaveOptions { get; set; }

    /// <summary>Presentation paths with FileSystem wildcard expansion.</summary>
    [Parameter(Mandatory = true, Position = 0, ValueFromPipeline = true, ParameterSetName = PathSet)]
    [Parameter(Mandatory = true, Position = 0, ValueFromPipeline = true, ParameterSetName = PathContentSet)]
    [SupportsWildcards]
    [ValidateNotNullOrEmpty]
    public string Path { get; set; } = string.Empty;

    /// <summary>Presentation path without wildcard expansion; accepts FileInfo.FullName and provider PSPath.</summary>
    [Parameter(Mandatory = true, ValueFromPipelineByPropertyName = true, ParameterSetName = LiteralPathSet)]
    [Parameter(Mandatory = true, ValueFromPipelineByPropertyName = true, ParameterSetName = LiteralPathContentSet)]
    [Alias("FullName", "PSPath")]
    [ValidateNotNullOrEmpty]
    public string LiteralPath { get; set; } = string.Empty;

    /// <summary>Return a read-only live presentation.</summary>
    [Parameter(ParameterSetName = PathSet)]
    [Parameter(ParameterSetName = LiteralPathSet)]
    public SwitchParameter ReadOnly { get; set; }

    /// <summary>Source password as a SecureString, credential, or warned plaintext value.</summary>
    [Parameter]
    [OfficePasswordTransformation]
    public SecureString? Password { get; set; }

    /// <summary>Native load options or a hashtable, for example <c>@{ MaxInputBytes = 50MB }</c>.</summary>
    [Parameter]
    [OfficeOptionsTransformation(typeof(PowerPointLoadOptions)), ValidateNotNull]
    public PowerPointLoadOptions? LoadOptions { get; set; }

    /// <summary>Apply the engine's untrusted package limits, for presentations from outside.</summary>
    [Parameter]
    public SwitchParameter Untrusted { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        bool literal = ParameterSetName is LiteralPathSet or LiteralPathContentSet;
        foreach (string input in OfficePath.ResolveInput(SessionState, literal ? LiteralPath : Path, literal)) {
            RunDocument(input, isNew: false, force: false,
                path => PowerPointDocumentService.LoadDocument(path!, Password.ToPlainText(), ReadOnly.IsPresent, LoadOptions, Untrusted.IsPresent),
                // The source password belongs to Load; omitting a save override keeps the document's existing encryption.
                (document, path, allowLoss) => document.Save(path, PowerPointDocumentService.NativeSaveOptions(SaveOptions, allowLoss, null, passwordBound: false)),
                saveOptions: SaveOptions);
        }
    }

    /// <inheritdoc />
    protected override void InvokeContent(PowerPointDocument document) =>
        PowerPointDocumentService.InvokeContent(document, Content!);
}
