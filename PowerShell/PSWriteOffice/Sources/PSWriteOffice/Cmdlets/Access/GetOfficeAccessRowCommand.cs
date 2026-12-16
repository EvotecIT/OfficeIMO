using System.Management.Automation;
using OfficeIMO.Access;
using PSWriteOffice.Foundation;

namespace PSWriteOffice.Cmdlets.Access;

/// <summary>Streams native or modeled table rows as PowerShell objects.</summary>
/// <example>
///   <summary>Streams native or modeled table rows as PowerShell objects.</summary>
///   <code>$database | Get-OfficeAccessRow -Table Contacts | Export-Csv ./contacts.csv -NoTypeInformation</code>
/// </example>
/// <example>
///   <summary>Sample a large table.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>$database = Open-OfficeAccess -Path .\Data\Sales.accdb
/// Get-OfficeAccessRow -Document $database -Table Orders -MaxRows 1000 |
///     Sort-Object Total -Descending |
///     Select-Object -First 10 OrderId, CustomerId, Total</code>
///   <para>Reads the first 1000 orders and shows the biggest ones.</para>
/// </example>
[Cmdlet(VerbsCommon.Get, "OfficeAccessRow", DefaultParameterSetName = "Document")]
[OutputType(typeof(PSObject))]
public sealed class GetOfficeAccessRowCommand : OfficeCmdlet {
    /// <summary>Live database document.</summary>
    [Parameter(ValueFromPipeline = true, ParameterSetName = "Document")]
    public AccessDocument? Document { get; set; }

    /// <summary>Table to read: its name, or the table itself, for example from Get-OfficeAccessTable.</summary>
    [Parameter(Mandatory = true, Position = 0, ParameterSetName = "Document")]
    [Parameter(Mandatory = true, ValueFromPipeline = true, ParameterSetName = "Table")]
    [ValidateNotNull]
    public object Table { get; set; } = null!;

    /// <summary>Maximum rows emitted; a partial result produces a warning.</summary>
    [Parameter]
    [ValidateRange(1L, long.MaxValue)]
    public long MaxRows { get; set; } = 1000000;

    /// <inheritdoc />
    protected override void ProcessRecord() {
        AccessTable table = OfficeArgumentValue.Unwrap(Table) switch {
            AccessTable supplied => supplied,
            string name => ResolveDocument(Document).Tables[name],
            _ => throw new PSArgumentException("Table accepts an AccessTable or a table name.", nameof(Table))
        };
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
