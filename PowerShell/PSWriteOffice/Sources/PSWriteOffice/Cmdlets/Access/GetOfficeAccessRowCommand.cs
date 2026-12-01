using System.Management.Automation;
using OfficeIMO.Access;

namespace PSWriteOffice.Cmdlets.Access;

/// <summary>Streams native or modeled table rows as PowerShell objects.</summary>
/// <example>
///   <summary>Streams native or modeled table rows as PowerShell objects.</summary>
///   <code>$database | Get-OfficeAccessRow -Table Contacts | Export-Csv ./contacts.csv -NoTypeInformation</code>
/// </example>
[Cmdlet(VerbsCommon.Get, "OfficeAccessRow", DefaultParameterSetName = "Document")]
[OutputType(typeof(PSObject))]
public sealed class GetOfficeAccessRowCommand : PSCmdlet {
    /// <summary>Live database document.</summary>
    [Parameter(Mandatory = true, ValueFromPipeline = true, ParameterSetName = "Document")]
    public AccessDocument Document { get; set; } = null!;

    /// <summary>Table name.</summary>
    [Parameter(Mandatory = true, Position = 0)]
    public string Table { get; set; } = string.Empty;

    /// <summary>Maximum rows emitted; a partial result produces a warning.</summary>
    [Parameter]
    [ValidateRange(1L, long.MaxValue)]
    public long MaxRows { get; set; } = 1000000;

    /// <inheritdoc />
    protected override void ProcessRecord() {
        AccessTable table = Document.Tables[Table];
        using var reader = table.OpenDataReader();
        long count = 0;
        while (count < MaxRows && reader.Read()) {
            var row = new PSObject();
            for (int index = 0; index < reader.FieldCount; index++)
                row.Properties.Add(new PSNoteProperty(reader.GetName(index), reader.IsDBNull(index) ? null : reader.GetValue(index)));
            WriteObject(row);
            count++;
        }

        // A declared remainder avoids traversing another row when the reader has the same limit.
        if (count == MaxRows && (table.RowCount > count || reader.Read()))
            WriteWarning("The selected row limit was reached; the output is partial.");
    }
}
