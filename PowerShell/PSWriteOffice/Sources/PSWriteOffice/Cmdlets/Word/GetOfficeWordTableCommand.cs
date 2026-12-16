using System.Management.Automation;
using System.Text.RegularExpressions;
using OfficeIMO;
using OfficeIMO.Word;
using PSWriteOffice.Services.Word;

namespace PSWriteOffice.Cmdlets.Word;

/// <summary>Gets tables, optionally only those with a cell matching a pattern.</summary>
/// <example>
///   <summary>Get the tables of a document</summary>
///   <code>Get-OfficeWordTable -Path .\Reports\Q3-Sales.docx</code>
///   <para>Returns every top-level table.</para>
/// </example>
/// <example>
///   <summary>Find a table by its content and extend it</summary>
///   <code>$doc = Open-OfficeWord -Path .\Projects\Northwind-Risks.docx
/// $table = Get-OfficeWordTable -Document $doc -Pattern 'Owner' | Select-Object -First 1
/// $table | Add-OfficeWordTableRow -InputObject 'Licence renewal delayed', 'Procurement', 'Medium', 'Escalate to vendor'
/// Save-OfficeWord -Document $doc
/// Close-OfficeWord -Document $doc</code>
///   <para>Selects the table whose cells mention Owner and appends a row before saving.</para>
/// </example>
[Cmdlet(VerbsCommon.Get, "OfficeWordTable", DefaultParameterSetName = "Document")]
[OutputType(typeof(WordTable))]
public sealed class GetOfficeWordTableCommand : PSCmdlet {
    /// <summary>Document paths; supports wildcards.</summary>
    [Parameter(ParameterSetName = "Path", Mandatory = true, Position = 0, ValueFromPipeline = true)]
    [SupportsWildcards]
    public string[] Path { get; set; } = Array.Empty<string>();

    /// <summary>Include tables nested in cells.</summary>
    [Parameter(ParameterSetName = "Path")]
    [Parameter(ParameterSetName = "LiteralPath")]
    [Parameter(ParameterSetName = "Document")]
    [Parameter(ParameterSetName = "Section")]
    public SwitchParameter IncludeNested { get; set; }

    /// <summary>Optional regular expression, or literal text with SimpleMatch.</summary>
    [Parameter(ParameterSetName = "Path")]
    [Parameter(ParameterSetName = "LiteralPath")]
    [Parameter(ParameterSetName = "Document")]
    [Parameter(ParameterSetName = "Section")]
    public string? Pattern { get; set; }

    /// <summary>Treat Pattern as literal text.</summary>
    [Parameter(ParameterSetName = "Path")]
    [Parameter(ParameterSetName = "LiteralPath")]
    [Parameter(ParameterSetName = "Document")]
    [Parameter(ParameterSetName = "Section")]
    public SwitchParameter SimpleMatch { get; set; }

    /// <summary>Use case-sensitive matching.</summary>
    [Parameter(ParameterSetName = "Path")]
    [Parameter(ParameterSetName = "LiteralPath")]
    [Parameter(ParameterSetName = "Document")]
    [Parameter(ParameterSetName = "Section")]
    public SwitchParameter CaseSensitive { get; set; }

    /// <summary>Exact document paths, including literal brackets.</summary>
    [Parameter(ParameterSetName = "LiteralPath", Mandatory = true, ValueFromPipelineByPropertyName = true)]
    [Alias("PSPath", "FullName")]
    public string[] LiteralPath { get; set; } = Array.Empty<string>();

    /// <summary>Caller-owned document; omission uses the enclosing Word content block.</summary>
    [Parameter(ParameterSetName = "Document", ValueFromPipeline = true)]
    public WordDocument? Document { get; set; }

    /// <summary>Caller-owned section to inspect.</summary>
    [Parameter(ParameterSetName = "Section", Mandatory = true, ValueFromPipeline = true)]
    public WordSection? Section { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        if (ParameterSetName == "Section") InspectSection(Section!);
        else WordQuerySource.Visit(this, ParameterSetName, Path, LiteralPath, Document, InspectDocument);
    }

    private void InspectDocument(WordDocument document) => Emit(IncludeNested ? document.TablesIncludingNestedTables : document.Tables);
    private void InspectSection(WordSection section) => Emit(IncludeNested ? section.TablesIncludingNestedTables : section.Tables);

    private void Emit(IEnumerable<WordTable> items) {
        if (Pattern != null) {
            var matches = SimpleMatch ? WordObjectSearch.CreateTextMatcher(Pattern, CaseSensitive)
                : WordObjectSearch.CreateRegexMatcher(Pattern, CaseSensitive);
            items = items.Where(item => WordObjectSearch.MatchesTable(item, matches));
        }
        WriteObject(items, true);
    }
}
