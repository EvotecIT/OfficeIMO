using System.Management.Automation;
using System.Security;
using OfficeIMO.Word;
using PSWriteOffice.Foundation;
using PSWriteOffice.Services.Word;

namespace PSWriteOffice.Cmdlets.Word;

/// <summary>Opens a Word document for explicit editing, or saves and closes a completed content block.</summary>
/// <para>Opening preserves the document's theme and encryption. Without a block the document remains live. A failed block leaves the source unchanged; read-only input cannot run an authoring block. LoadOptions and SaveOptions accept native options or a hashtable.</para>
/// <example><summary>Open a literal file path from a file pipeline.</summary>
/// <code>$document = Get-Item './Review[final].docx' | Open-OfficeWord
/// $document | Close-OfficeWord</code></example>
/// <example><summary>Edit and save an existing document atomically.</summary>
/// <code>Open-OfficeWord -Path ./Report.docx -PassThru {
///     WordParagraph 'Reviewed and approved'
/// }</code></example>
/// <example><summary>Read an uploaded document with untrusted package limits.</summary>
/// <code>$document = Open-OfficeWord -LiteralPath ./uploads/report.docx -Untrusted -ReadOnly
/// $document | Close-OfficeWord</code></example>
[Cmdlet(VerbsCommon.Open, "OfficeWord", DefaultParameterSetName = PathSet, SupportsShouldProcess = true)]
[OutputType(typeof(WordDocument), ParameterSetName = new[] { PathSet, LiteralPathSet })]
[OutputType(typeof(FileInfo), ParameterSetName = new[] { PathContentSet, LiteralPathContentSet })]
public sealed class OpenOfficeWordCommand : OfficeLifecycleCmdlet<WordDocument> {
    private const string PathSet = "Path";
    private const string LiteralPathSet = "LiteralPath";
    private const string PathContentSet = "PathContent";
    private const string LiteralPathContentSet = "LiteralPathContent";

    /// <summary>An authoring block; the document is saved only after the block completes.</summary>
    [Parameter(Mandatory = true, ParameterSetName = PathContentSet, Position = 1)]
    [Parameter(Mandatory = true, ParameterSetName = LiteralPathContentSet, Position = 0)]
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
    [OfficeOptionsTransformation(typeof(WordSaveOptions)), ValidateNotNull]
    public WordSaveOptions? SaveOptions { get; set; }

    /// <summary>Word document path with FileSystem wildcard expansion.</summary>
    [Parameter(Mandatory = true, Position = 0, ParameterSetName = PathSet)]
    [Parameter(Mandatory = true, Position = 0, ParameterSetName = PathContentSet)]
    [SupportsWildcards]
    [ValidateNotNullOrEmpty]
    public string Path { get; set; } = string.Empty;

    /// <summary>Word document path without wildcard expansion; accepts FileInfo.FullName and provider PSPath.</summary>
    [Parameter(Mandatory = true, ValueFromPipeline = true, ValueFromPipelineByPropertyName = true, ParameterSetName = LiteralPathSet)]
    [Parameter(Mandatory = true, ValueFromPipeline = true, ValueFromPipelineByPropertyName = true, ParameterSetName = LiteralPathContentSet)]
    [Alias("FullName", "PSPath")]
    [ValidateNotNullOrEmpty]
    public string LiteralPath { get; set; } = string.Empty;

    /// <summary>Return a read-only live document.</summary>
    [Parameter(ParameterSetName = PathSet)]
    [Parameter(ParameterSetName = LiteralPathSet)]
    public SwitchParameter ReadOnly { get; set; }

    /// <summary>Source password as a SecureString, credential, or warned plaintext value.</summary>
    [Parameter]
    [OfficePasswordTransformation]
    public SecureString? Password { get; set; }

    /// <summary>Native load options or a hashtable, for example <c>@{ MaxInputBytes = 50MB }</c>.</summary>
    [Parameter]
    [OfficeOptionsTransformation(typeof(WordLoadOptions)), ValidateNotNull]
    public WordLoadOptions? LoadOptions { get; set; }

    /// <summary>Apply the engine's untrusted package limits, for documents from outside.</summary>
    [Parameter]
    public SwitchParameter Untrusted { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        bool literal = ParameterSetName is LiteralPathSet or LiteralPathContentSet;
        foreach (string input in OfficePath.ResolveInput(SessionState, literal ? LiteralPath : Path, literal)) {
            RunDocument(input, isNew: false, force: false,
                path => WordDocumentService.LoadDocument(path!, ReadOnly.IsPresent, autoSave: false,
                    Password.ToPlainText(), LoadOptions, Untrusted.IsPresent),
                (document, path, allowLoss) => document.Save(path, WordDocumentService.NativeSaveOptions(SaveOptions, allowLoss, null, passwordBound: false)),
                saveOptions: SaveOptions);
        }
    }

    /// <inheritdoc />
    protected override void InvokeContent(WordDocument document) => WordDocumentService.InvokeDsl(document, Content!);
}
