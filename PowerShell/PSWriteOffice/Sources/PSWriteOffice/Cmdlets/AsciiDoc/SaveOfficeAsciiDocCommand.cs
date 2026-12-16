using System.Management.Automation;
using OfficeIMO.AsciiDoc;
using PSWriteOffice.Foundation;

namespace PSWriteOffice.Cmdlets.AsciiDoc;

/// <summary>Saves an OfficeIMO AsciiDoc document.</summary>
/// <example>
///   <summary>Load, edit, and save an AsciiDoc document.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>$document = Open-OfficeAsciiDoc -Path .\Guide.adoc
/// $document | Save-OfficeAsciiDoc -Path .\Guide-normalized.adoc -Mode Canonical</code>
/// </example>
/// <example>
///   <summary>Normalize AsciiDoc formatting.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>Get-ChildItem -Path .\docs -Filter *.adoc | ForEach-Object {
///     $doc = Open-OfficeAsciiDoc -LiteralPath $_.FullName
///     Save-OfficeAsciiDoc -Document $doc -Path $_.FullName -Mode Canonical -LineEnding LF
/// }</code>
///   <para>Rewrites every file in canonical form with LF line endings.</para>
/// </example>
[Cmdlet(VerbsData.Save, "OfficeAsciiDoc", SupportsShouldProcess = true, DefaultParameterSetName = "Document")]
[OutputType(typeof(FileInfo))]
public sealed class SaveOfficeAsciiDocCommand : OfficeSaveCmdlet
{
    /// <summary>AsciiDoc document to save.</summary>
    [Parameter(Mandatory = true, ValueFromPipeline = true, ParameterSetName = "Document")]
    public AsciiDocDocument Document { get; set; } = null!;

    /// <summary>Destination file. Defaults to the document's associated path.</summary>
    [Parameter(Position = 0), ValidateNotNullOrEmpty]
    public string? Path { get; set; }

    /// <summary>Save options, or a hashtable of their properties. Parameters given explicitly override them.</summary>
    [Parameter, OfficeOptionsTransformation(typeof(AsciiDocSaveOptions)), ValidateNotNull]
    public AsciiDocSaveOptions? SaveOptions { get; set; }

    /// <summary>Writer mode. Preserve retains unchanged source; Canonical emits stable formatting.</summary>
    [Parameter]
    public AsciiDocWriterMode? Mode { get; set; }

    /// <summary>Canonical line ending: LF, CRLF, or CR. Omit it to retain the source preference.</summary>
    [Parameter]
    public OfficeLineEnding? LineEnding { get; set; }

    /// <summary>Accept the content loss the save reports. Without it, a save that would lose content is refused.</summary>
    [Parameter]
    public SwitchParameter AllowLoss { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        string output = SavePath(Path, Document.FilePath);
        SaveDocument(output, "Save AsciiDoc document", () => Document.Save(output, BuildOptions()));
    }

    /// <inheritdoc />
    protected override void SaveFailed(Exception error, string destination) => Rethrow(error);

    private AsciiDocSaveOptions BuildOptions() {
        var options = SaveOptions?.Clone() ?? new AsciiDocSaveOptions { Mode = AsciiDocWriterMode.Preserve, NewLine = null };
        ApplySavePolicies(options, SaveOptions);
        if (Mode.HasValue) options.Mode = Mode.Value;
        if (LineEnding.HasValue) options.NewLine = OfficeLineEndingUtilities.ToText(LineEnding.Value);
        return options;
    }
}
