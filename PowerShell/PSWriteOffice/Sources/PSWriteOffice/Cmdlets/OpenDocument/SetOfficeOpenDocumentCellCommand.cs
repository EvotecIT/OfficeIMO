using System.Management.Automation;
using OfficeIMO.OpenDocument;
using PSWriteOffice.Services.OpenDocument;

namespace PSWriteOffice.Cmdlets.OpenDocument;

/// <summary>Sets a typed cell value in an OpenDocument spreadsheet. Rows and columns count from 1.</summary>
/// <example>
///   <summary>Set typed values inside the active worksheet.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>Set-OfficeOpenDocumentCell -Row 1 -Column 1 -Value 'Healthy'
/// Set-OfficeOpenDocumentCell -Row 1 -Column 2 -Value $true</code>
/// </example>
/// <example>
///   <summary>Write a disk report.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>$disks = Get-CimInstance -ClassName Win32_LogicalDisk -Filter 'DriveType = 3'
/// New-OfficeOpenDocument -Path .\Reports\Disks.ods {
///     OpenDocumentSheet 'Disks' {
///         Set-OfficeOpenDocumentCell -Row 1 -Column 1 -Value 'Drive'
///         Set-OfficeOpenDocumentCell -Row 1 -Column 2 -Value 'Free GB'
///         Set-OfficeOpenDocumentCell -Row 1 -Column 3 -Value 'Checked'
///         $row = 2
///         foreach ($disk in $disks) {
///             Set-OfficeOpenDocumentCell -Row $row -Column 1 -Value $disk.DeviceID
///             Set-OfficeOpenDocumentCell -Row $row -Column 2 -Value ([math]::Round($disk.FreeSpace / 1GB, 1))
///             Set-OfficeOpenDocumentCell -Row $row -Column 3 -Value (Get-Date)
///             $row++
///         }
///     }
/// }</code>
///   <para>Writes typed numbers and dates so the spreadsheet can sum and sort them.</para>
/// </example>
[Cmdlet(VerbsCommon.Set, "OfficeOpenDocumentCell", DefaultParameterSetName = "Default")]
[OutputType(typeof(OdsCell))]
public sealed class SetOfficeOpenDocumentCellCommand : PSCmdlet {
    /// <summary>Worksheet target. Omit inside Add-OfficeOpenDocumentSheet -Content.</summary>
    [Parameter(ValueFromPipeline = true, ParameterSetName = "Default")]
    public OdsSheet? Sheet { get; set; }

    /// <summary>Row number, starting at 1.</summary>
    [Parameter(Mandatory = true)]
    [ValidateRange(1L, long.MaxValue)]
    public long Row { get; set; }

    /// <summary>Column number, starting at 1.</summary>
    [Parameter(Mandatory = true)]
    [ValidateRange(1L, long.MaxValue)]
    public long Column { get; set; }

    /// <summary>String, number, decimal, boolean, date, date-time offset, or time span value.</summary>
    [Parameter(Mandatory = true, Position = 0)]
    [AllowNull]
    public object? Value { get; set; }

    /// <summary>Emit the updated cell.</summary>
    [Parameter]
    public SwitchParameter PassThru { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        OdsSheet sheet = Sheet ?? OpenDocumentDslContext.Require(this).RequireSheet();
        OdsCell cell = sheet.Cell(Row - 1, Column - 1);
        object? value = Value is PSObject psObject ? psObject.BaseObject : Value;
        switch (value) {
            case null: cell.ClearValue(); break;
            case bool boolean: cell.Boolean(boolean); break;
            case sbyte number: cell.Number(number); break;
            case byte number: cell.Number(number); break;
            case short number: cell.Number(number); break;
            case ushort number: cell.Number(number); break;
            case int number: cell.Number(number); break;
            case uint number: cell.Number(number); break;
            case long number: cell.Number(number); break;
            case ulong number: cell.Number(number); break;
            case float number: cell.Number(number); break;
            case double number: cell.Number(number); break;
            case decimal number: cell.Decimal(number); break;
            case DateTime date: cell.Date(date); break;
            case DateTimeOffset dateTime: cell.DateTime(dateTime); break;
            case TimeSpan time: cell.Duration(time); break;
            default: cell.Text(LanguagePrimitives.ConvertTo<string>(value)); break;
        }
        if (PassThru.IsPresent) WriteObject(cell);
    }
}
