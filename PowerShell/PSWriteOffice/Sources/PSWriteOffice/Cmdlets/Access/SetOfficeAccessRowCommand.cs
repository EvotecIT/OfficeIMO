using System.Management.Automation;
using OfficeIMO.Access;
using PSWriteOffice.Foundation;
using PSWriteOffice.Services.Access;

namespace PSWriteOffice.Cmdlets.Access;

/// <summary>Update one row by primary key in an open database. Save the document explicitly.</summary>
/// <example>
///   <summary>Update the contact with key 12 in the open document.</summary>
///   <code>$table | Set-OfficeAccessRow -Key 12 -InputObject @{ DisplayName = 'Ada' }</code>
/// </example>
/// <example>
///   <summary>Edit a loaded table.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>$table | Set-OfficeAccessRow -Key 42 -InputObject @{ DisplayName = 'Anna' } -PassThru</code>
///   <para>Updates selected fields on a row identified by its integer primary key.</para>
/// </example>
[Cmdlet(VerbsCommon.Set, "OfficeAccessRow")]
[OutputType(typeof(AccessTable))]
public sealed class SetOfficeAccessRowCommand : OfficeCmdlet {
    /// <summary>Local table with an Int32 or AutoNumber primary key.</summary>
    [Parameter(ValueFromPipeline = true)]
    public AccessTable? Table { get; set; }

    /// <summary>Primary key of the existing row.</summary>
    [Parameter(Mandatory = true)]
    public int Key { get; set; }

    /// <summary>Changed fields. Omitted values remain untouched and explicit null clears the field.</summary>
    [Parameter(Mandatory = true, Position = 0)]
    public PSObject InputObject { get; set; } = null!;

    /// <summary>Return the changed table.</summary>
    [Parameter]
    public SwitchParameter PassThru { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        var table = ResolveDocument(Table);
        table.EditRows(new[] { AccessRowEdit.Update(Key, AccessPowerShellInput.ToRow(table, InputObject)) });
        if (PassThru) WriteObject(table);
    }
}
