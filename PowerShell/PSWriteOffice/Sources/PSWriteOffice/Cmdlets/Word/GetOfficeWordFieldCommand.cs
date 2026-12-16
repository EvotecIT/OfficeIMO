using System.Management.Automation;
using OfficeIMO.Word;
using PSWriteOffice.Services.Word;

namespace PSWriteOffice.Cmdlets.Word;

/// <summary>Gets fields, filtered by type or field code text.</summary>
/// <example>
///   <summary>List fields</summary>
///   <code>Get-OfficeWordField -Path .\Templates\Welcome.docx</code>
///   <para>Returns every field in the document.</para>
/// </example>
/// <example>
///   <summary>Check a template for merge fields</summary>
///   <code>Get-OfficeWordField -Path .\Templates\Welcome.docx -FieldType MergeField</code>
///   <para>Lists the MERGEFIELD fields of a template before running a mail merge.</para>
/// </example>
[Cmdlet(VerbsCommon.Get, "OfficeWordField", DefaultParameterSetName = "Document")]
[OutputType(typeof(WordField))]
public sealed class GetOfficeWordFieldCommand : PSCmdlet {
    /// <summary>Path for this inspection.</summary>
    [Parameter(ParameterSetName = "Path", Mandatory = true, Position = 0, ValueFromPipeline = true)]
    [SupportsWildcards]
    public string[] Path { get; set; } = Array.Empty<string>();
    /// <summary>FieldType for this inspection.</summary>
    [Parameter(ParameterSetName = "Path")]
    [Parameter(ParameterSetName = "LiteralPath")]
    [Parameter(ParameterSetName = "Document")]
    public WordFieldType[]? FieldType { get; set; }
    /// <summary>Contains for this inspection.</summary>
    [Parameter(ParameterSetName = "Path")]
    [Parameter(ParameterSetName = "LiteralPath")]
    [Parameter(ParameterSetName = "Document")]
    public string? Contains { get; set; }
    /// <summary>CaseSensitive for this inspection.</summary>
    [Parameter(ParameterSetName = "Path")]
    [Parameter(ParameterSetName = "LiteralPath")]
    [Parameter(ParameterSetName = "Document")]
    public SwitchParameter CaseSensitive { get; set; }
    /// <summary>LiteralPath for this inspection.</summary>
    [Parameter(ParameterSetName = "LiteralPath", Mandatory = true, ValueFromPipelineByPropertyName = true)]
    [Alias("PSPath", "FullName")]
    public string[] LiteralPath { get; set; } = Array.Empty<string>();
    /// <summary>Document for this inspection.</summary>
    [Parameter(ParameterSetName = "Document", ValueFromPipeline = true)]
    public WordDocument? Document { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        WordQuerySource.Visit(this, ParameterSetName, Path, LiteralPath, Document, Inspect);
    }

    private void Inspect(WordDocument document) {
        IEnumerable<WordField> items = document.Fields;
        if (FieldType != null && FieldType.Length > 0) items = items.Where(item => item.FieldType.HasValue && FieldType.Contains(item.FieldType.Value));
        if (Contains != null) {
            var comparison = CaseSensitive ? StringComparison.Ordinal : StringComparison.OrdinalIgnoreCase;
            items = items.Where(item => item.Field.IndexOf(Contains, comparison) >= 0);
        }
        WriteObject(items, true);
    }
}
