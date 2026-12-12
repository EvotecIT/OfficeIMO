using System.Management.Automation;
using OfficeIMO;
using OfficeIMO.Access;
using PSWriteOffice.Foundation;
using PSWriteOffice.Services;
using PSWriteOffice.Services.Access;
namespace PSWriteOffice.Cmdlets.Access;

/// <summary>Appends PowerShell objects or dictionaries using the declared field types.</summary>
/// <example>
///   <summary>Appends PowerShell objects or dictionaries using the declared field types.</summary>
///   <code>$rows | Add-OfficeAccessRow -Table $table</code>
/// </example>
[Cmdlet(VerbsCommon.Add, "OfficeAccessRow", DefaultParameterSetName = "Table", SupportsShouldProcess = true)]
[OutputType(typeof(AccessTable))]
[Alias("AccessRow") ]
public sealed class AddOfficeAccessRowCommand : OfficeCmdlet {
    /// <summary>Local destination table. For a loaded table supply Key.</summary>
    [Parameter(ParameterSetName = "Table")]
    public AccessTable? Table { get; set; }

    /// <summary>Explicit Int32 primary key for an insertion into a loaded database. Omit the key field from InputObject.</summary>
    [Parameter]
    public int? Key { get; set; }

    /// <summary>One row; omitted properties remain absent, and explicit null remains null.</summary>
    [Parameter(Mandatory = true, ValueFromPipeline = true, Position = 0)]
    public PSObject[] InputObject { get; set; } = Array.Empty<PSObject>();

    /// <summary>Return the created or changed object.</summary>
    [Parameter]
    public SwitchParameter PassThru { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        var table = ResolveDocument(Table);
        if (Key.HasValue && InputObject.Length != 1) throw new PSArgumentException("Choose one row for each key.");
        if (!ShouldProcess(table.Name, "Add Access row data")) return;
        foreach (var input in InputObject) {
            var values = AccessPowerShellInput.ToRow(table, input);
            if (Key.HasValue) table.EditRows(new[] { AccessRowEdit.Insert(Key.Value, values) });
            else table.AppendRow(values);
        }
        if (PassThru.IsPresent) WriteObject(table);
    }
}
