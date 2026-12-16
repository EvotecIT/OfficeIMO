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
/// <example>
///   <summary>Load services into a table.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>New-OfficeAccess -Path .\Data\Services.accdb -Title 'Service inventory' {
///     AccessTable Services {
///         AccessColumn Name -MaxLength 128
///         AccessColumn DisplayName -MaxLength 255
///         AccessColumn Status -MaxLength 20
///         Get-Service | Select-Object Name, DisplayName, @{ Name = 'Status'; Expression = { "$($_.Status)" } } | AccessRow
///     }
/// }</code>
///   <para>Defines fields and appends one row per Windows service.</para>
/// </example>
[Cmdlet(VerbsCommon.Add, "OfficeAccessRow", DefaultParameterSetName = "Table")]
[OutputType(typeof(AccessTable))]
[Alias("AccessRow") ]
public sealed class AddOfficeAccessRowCommand : OfficeCmdlet {
    /// <summary>Local destination table. For a loaded table supply Key.</summary>
    [Parameter(ParameterSetName = "Table")]
    public AccessTable? Table { get; set; }

    /// <summary>Int32 primary key for a row added to a loaded database. Leave the key field out of InputObject.</summary>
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
        foreach (var input in InputObject) {
            var values = AccessPowerShellInput.ToRow(table, input);
            if (Key.HasValue) table.EditRows(new[] { AccessRowEdit.Insert(Key.Value, values) });
            else table.AppendRow(values);
        }
        if (PassThru.IsPresent) WriteObject(table);
    }
}
