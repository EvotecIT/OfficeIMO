using System.Management.Automation;
using OfficeIMO;
using OfficeIMO.Access;
using PSWriteOffice.Foundation;

namespace PSWriteOffice.Cmdlets.Access;

/// <summary>Lists native table definitions and schema without executing their content.</summary>
/// <example>
///   <summary>Lists native table definitions and schema without executing their content.</summary>
///   <code>$database | Get-OfficeAccessTable | Select-Object Name, RowCount, Columns</code>
/// </example>
/// <example>
///   <summary>Document a database schema.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>$database = Open-OfficeAccess -Path .\Data\Sales.accdb
/// New-OfficeMarkdown -Path .\Docs\Sales-Schema.md -Force {
///     MarkdownHeading 'Sales database schema'
///     foreach ($table in Get-OfficeAccessTable -Document $database -Name Customers, Orders) {
///         MarkdownHeading $table.Name -Level 2
///         MarkdownTable -InputObject ($table.Columns | Select-Object Name, DataType, MaxLength)
///     }
/// }
/// Close-OfficeAccess -Document $database</code>
///   <para>Writes the fields of two tables to a Markdown page.</para>
/// </example>
[Cmdlet(VerbsCommon.Get, "OfficeAccessTable", DefaultParameterSetName = "Document")]
[OutputType(typeof(AccessTable))]
public sealed class GetOfficeAccessTableCommand : OfficeCmdlet {
    /// <summary>Live database document.</summary>
    [Parameter(ValueFromPipeline = true, ParameterSetName = "Document")]
    public AccessDocument? Document { get; set; }

    /// <summary>Optional table names.</summary>
    [Parameter(Position = 0)]
    public string[]? Name { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        foreach (var table in ResolveDocument(Document).Tables) {
            if (Name == null || Name.Contains(table.Name, StringComparer.OrdinalIgnoreCase)) WriteObject(table);
        }
    }
}
