using OfficeIMO.Excel;
using System.Management.Automation;

namespace PSWriteOffice.Services.Excel;

internal static class ExcelTableStyleOptionService
{
    public static bool? IsSwitchPresent(PSCmdlet cmdlet, string parameterName, SwitchParameter value)
    {
        return cmdlet.MyInvocation.BoundParameters.ContainsKey(parameterName) ? value.IsPresent : (bool?)null;
    }

    public static void Apply(
        ExcelSheet sheet,
        string? tableOrRange,
        ExcelTableStyle style,
        bool? firstColumn,
        bool? lastColumn,
        bool? noBandedRows,
        bool? bandedColumns)
    {
        if (string.IsNullOrWhiteSpace(tableOrRange))
        {
            return;
        }

        if (!firstColumn.HasValue && !lastColumn.HasValue && !noBandedRows.HasValue && !bandedColumns.HasValue)
        {
            return;
        }

        sheet.TableStyle(
            tableOrRange!,
            style,
            firstColumn: firstColumn,
            lastColumn: lastColumn,
            bandedRows: noBandedRows.HasValue ? !noBandedRows.Value : (bool?)null,
            bandedColumns: bandedColumns);
    }
}
