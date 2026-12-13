using System.Management.Automation;
using OfficeIMO.Yaml;
using PSWriteOffice.Foundation;
using PSWriteOffice.Services.Yaml;

namespace PSWriteOffice.Cmdlets.Yaml;

/// <summary>Saves a live YAML document and keeps it available.</summary>
/// <para>The default save is minimal-change: untouched text is copied from the source, in the encoding and byte-order
/// mark it was loaded with, and only edited nodes are written anew. WriteOptions with Reformat rewrites the whole
/// document through the writer.</para>
/// <example><summary>Save to the file the document was opened from.</summary>
/// <code>Save-OfficeYaml -Document $document</code></example>
/// <example><summary>Write a reformatted copy with four-space mappings.</summary>
/// <code>Save-OfficeYaml -Document $document -Path ./out/values.yaml -WriteOptions @{ Reformat = $true; MappingIndent = 4 } -PassThru</code></example>
[Cmdlet(VerbsData.Save, "OfficeYaml", SupportsShouldProcess = true, DefaultParameterSetName = "Document")]
[OutputType(typeof(FileInfo))]
public sealed class SaveOfficeYamlCommand : OfficeSaveCmdlet {
    /// <summary>YAML document to save.</summary>
    [Parameter(Mandatory = true, ValueFromPipeline = true, ParameterSetName = "Document"), ValidateNotNull]
    public YamlDocument Document { get; set; } = null!;
    /// <summary>Optional destination, which becomes the document's FilePath; omission saves to its FilePath.</summary>
    [Parameter(Position = 0), ValidateNotNullOrEmpty]
    public string? Path { get; set; }
    /// <summary>Native save settings or a hashtable of their properties.</summary>
    [Parameter, OfficeOptionsTransformation(typeof(YamlSaveOptions)), ValidateNotNull]
    public YamlSaveOptions? WriteOptions { get; set; }
    /// <summary>Accept the content loss the save reports. Without it, a save that would lose content is refused.</summary>
    [Parameter]
    public SwitchParameter AllowLoss { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        string? destination = Path ?? Document.FilePath;
        if (string.IsNullOrWhiteSpace(destination)) {
            InvalidArgument(new PSArgumentException("Supply Path when the document has no associated file."), Document);
            return;
        }
        destination = ResolveOutputPath(destination!);
        YamlSaveOptions options = WriteOptions?.Clone() ?? new YamlSaveOptions();
        if (MyInvocation.BoundParameters.ContainsKey(nameof(AllowLoss))) options.LossPolicy = AllowLoss.IsPresent ? OfficeLossPolicy.Report : OfficeLossPolicy.Fail;
        SaveDocument(destination, "Save YAML document", () => Document.Save(destination, options));
    }

    /// <inheritdoc />
    protected override void SaveFailed(Exception error, string destination) => WriteError(OfficeYamlDocuments.Error(error, destination));
}
