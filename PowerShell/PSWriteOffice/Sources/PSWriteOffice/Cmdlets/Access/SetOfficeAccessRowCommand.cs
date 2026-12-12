using System.Management.Automation;
using OfficeIMO.Access;
using PSWriteOffice.Services.Access;

namespace PSWriteOffice.Cmdlets.Access;

/// <summary>Update one row by primary key in a database opened with ReadWrite. Save the document explicitly.</summary>
/// <example>
///   <summary>Update the contact with key 12 in the open document.</summary>
///   <code>$table | Set-OfficeAccessRow -Key 12 -Values @{ DisplayName = 'Ada' }</code>
/// </example>
[Cmdlet(VerbsCommon.Set, "OfficeAccessRow", SupportsShouldProcess = true)]
[OutputType(typeof(AccessTable))]
public sealed class SetOfficeAccessRowCommand : PSCmdlet {
    /// <summary>Local table with an Int32 primary key.</summary>
    [Parameter(Mandatory = true, ValueFromPipeline = true)]
    public AccessTable Table { get; set; } = null!;

    /// <summary>Primary key of the existing row.</summary>
    [Parameter(Mandatory = true)]
    public int Key { get; set; }

    /// <summary>Changed fields. Omitted values remain untouched and explicit null clears the field.</summary>
    [Parameter(Mandatory = true)]
    public PSObject Values { get; set; } = null!;

    /// <summary>Return the changed table.</summary>
    [Parameter]
    public SwitchParameter PassThru { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        if (!ShouldProcess(Table.Name, $"Update Access row {Key}")) return;
        Table.EditRows(new[] { AccessRowEdit.Update(Key, AccessPowerShellInput.ToRow(Table, Values)) });
        if (PassThru) WriteObject(Table);
    }
}
