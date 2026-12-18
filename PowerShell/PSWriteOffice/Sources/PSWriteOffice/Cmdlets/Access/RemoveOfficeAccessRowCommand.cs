using System.Management.Automation;
using OfficeIMO.Access;
using PSWriteOffice.Foundation;

namespace PSWriteOffice.Cmdlets.Access;

/// <summary>Delete one row by primary key in an open database. Save the document explicitly.</summary>
/// <example>
///   <summary>Delete the contact with key 12 in the open document.</summary>
///   <code>$table | Remove-OfficeAccessRow -Key 12</code>
/// </example>
/// <example>
///   <summary>Edit a loaded table.</summary>
///   <code>$table | Remove-OfficeAccessRow -Key 42 -PassThru</code>
///   <para>Removes a row identified by its integer primary key.</para>
/// </example>
[Cmdlet(VerbsCommon.Remove, "OfficeAccessRow", SupportsShouldProcess = true)]
[OutputType(typeof(AccessTable))]
public sealed class RemoveOfficeAccessRowCommand : OfficeCmdlet {
    /// <summary>Local table with an Int32 or AutoNumber primary key.</summary>
    [Parameter(ValueFromPipeline = true)]
    public AccessTable? Table { get; set; }

    /// <summary>Primary key of the existing row.</summary>
    [Parameter(Mandatory = true)]
    public int Key { get; set; }

    /// <summary>Return the changed table.</summary>
    [Parameter]
    public SwitchParameter PassThru { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        var table = ResolveDocument(Table);
        if (!ShouldProcess(table.Name, "Delete row")) return;
        table.EditRows(new[] { AccessRowEdit.Delete(Key) });
        if (PassThru) WriteObject(table);
    }
}
