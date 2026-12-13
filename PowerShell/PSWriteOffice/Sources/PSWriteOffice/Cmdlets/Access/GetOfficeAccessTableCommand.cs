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
