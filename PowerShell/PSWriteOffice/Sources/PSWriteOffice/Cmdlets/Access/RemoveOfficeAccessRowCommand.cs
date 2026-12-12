using System.Management.Automation;
using OfficeIMO.Access;

namespace PSWriteOffice.Cmdlets.Access;

/// <summary>Delete one row by primary key in a database opened with ReadWrite. Save the document explicitly.</summary>
/// <example>
///   <summary>Delete the contact with key 12 in the open document.</summary>
///   <code>$table | Remove-OfficeAccessRow -Key 12</code>
/// </example>
[Cmdlet(VerbsCommon.Remove, "OfficeAccessRow", SupportsShouldProcess = true)]
[OutputType(typeof(AccessTable))]
public sealed class RemoveOfficeAccessRowCommand : PSCmdlet {
    /// <summary>Local table with an Int32 primary key.</summary>
    [Parameter(Mandatory = true, ValueFromPipeline = true)]
    public AccessTable Table { get; set; } = null!;

    /// <summary>Primary key of the existing row.</summary>
    [Parameter(Mandatory = true)]
    public int Key { get; set; }

    /// <summary>Return the changed table.</summary>
    [Parameter]
    public SwitchParameter PassThru { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        if (!ShouldProcess(Table.Name, $"Delete Access row {Key}")) return;
        Table.EditRows(new[] { AccessRowEdit.Delete(Key) });
        if (PassThru) WriteObject(Table);
    }
}
