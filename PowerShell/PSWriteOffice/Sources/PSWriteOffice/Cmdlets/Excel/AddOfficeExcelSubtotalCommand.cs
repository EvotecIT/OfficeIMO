using System.Management.Automation;
using OfficeIMO.Excel;
using PSWriteOffice.Foundation;
using OfficeIMO.Excel.Reports;
using PSWriteOffice.Services.Excel;

namespace PSWriteOffice.Cmdlets.Excel;

/// <summary>Adds grouped subtotal summary rows for a worksheet data range.</summary>
/// <example>
/// <summary>Subtotal a sorted range</summary>
/// <code>Open-OfficeExcel -Path .\Reports\Q3-Sales.xlsx {
///     ExcelSheet 'Orders' {
///         ExcelSubtotal -GroupColumn Region -ValueColumn Amount
///     }
/// }</code>
/// <para>Adds a subtotal row under each region group for the Amount column.</para>
/// </example>
/// <example>
/// <summary>Summarise spend per cost centre</summary>
/// <code>Open-OfficeExcel -Path .\Finance\Expenses-October.xlsx {
///     ExcelSheet 'Expenses' {
///         Invoke-OfficeExcelSort CostCentre
///         ExcelSubtotal -GroupColumn CostCentre -ValueColumn Amount, Vat -Function Sum -GrandTotalLabel 'All cost centres' -HideDetailRows
///     }
/// }</code>
/// <para>Sorts the expense lines by cost centre, then adds summed subtotals for amount and VAT with a grand total and collapsed detail rows.</para>
/// </example>
[Cmdlet(VerbsCommon.Add, "OfficeExcelSubtotal", DefaultParameterSetName = "Default")]
[Alias("ExcelSubtotal")]
[OutputType(typeof(ExcelSubtotalResult))]
public sealed class AddOfficeExcelSubtotalCommand : PSCmdlet
{

    /// <summary>Workbook to operate on outside the DSL context.</summary>
    [Parameter(ParameterSetName = "Default", ValueFromPipeline = true)]
    public ExcelDocument Document { get; set; } = null!;

    /// <summary>Worksheet name when using <see cref="Document"/>.</summary>
    [Parameter(ParameterSetName = "Default")]
    [OfficeSheetTransformation]
    public OfficeSheetSelector? Sheet { get; set; }

    /// <summary>Group column as a 1-based index, column letter, or header name.</summary>
    [Parameter(ParameterSetName = "Default", Mandatory = true)]
    public string GroupColumn { get; set; } = string.Empty;

    /// <summary>Value columns as 1-based indexes, column letters, or header names.</summary>
    [Parameter(ParameterSetName = "Default", Mandatory = true)]
    public string[] ValueColumn { get; set; } = Array.Empty<string>();

    /// <summary>Header row that contains source labels. Defaults to the first row of the used range.</summary>
    [Parameter(ParameterSetName = "Default")]
    public int? HeaderRow { get; set; }

    /// <summary>First data row. Defaults to the row after HeaderRow.</summary>
    [Parameter(ParameterSetName = "Default")]
    public int? DataStartRow { get; set; }

    /// <summary>Last data row. Defaults to the last row of the used range.</summary>
    [Parameter(ParameterSetName = "Default")]
    public int? DataEndRow { get; set; }

    /// <summary>First row for the generated summary block.</summary>
    [Parameter(ParameterSetName = "Default")]
    public int? SummaryStartRow { get; set; }

    /// <summary>Subtotal function.</summary>
    [Parameter(ParameterSetName = "Default")]
    public ExcelSubtotalFunction Function { get; set; } = ExcelSubtotalFunction.Sum;

    /// <summary>Skip writing a summary header row.</summary>
    [Parameter(ParameterSetName = "Default")]
    public SwitchParameter NoHeader { get; set; }

    /// <summary>Skip writing a grand total row.</summary>
    [Parameter(ParameterSetName = "Default")]
    public SwitchParameter NoGrandTotal { get; set; }

    /// <summary>Skip applying outline metadata to detail rows.</summary>
    [Parameter(ParameterSetName = "Default")]
    public SwitchParameter NoOutline { get; set; }

    /// <summary>Hide detail rows when applying outline metadata.</summary>
    [Parameter(ParameterSetName = "Default")]
    public SwitchParameter HideDetailRows { get; set; }

    /// <summary>Outline level used for grouped detail rows.</summary>
    [Parameter(ParameterSetName = "Default")]
    public int OutlineLevel { get; set; } = 1;

    /// <summary>Text appended to each group key in the subtotal label cell.</summary>
    [Parameter(ParameterSetName = "Default")]
    public string LabelSuffix { get; set; } = " Total";

    /// <summary>Label used for the optional grand total row.</summary>
    [Parameter(ParameterSetName = "Default")]
    public string GrandTotalLabel { get; set; } = "Grand Total";

    /// <summary>Emit OfficeIMO subtotal generation metadata.</summary>
    [Parameter(ParameterSetName = "Default")]
    public SwitchParameter PassThru { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord()
    {
        var sheet = ResolveSheet();
        var used = ResolveUsedRange(sheet);
        int headerRow = HeaderRow ?? used.FirstRow;
        int dataStartRow = DataStartRow ?? checked(headerRow + 1);
        int dataEndRow = DataEndRow ?? used.LastRow;
        int groupColumn = ResolveColumn(sheet, GroupColumn, headerRow, used.FirstColumn, used.LastColumn, nameof(GroupColumn));
        int[] valueColumns = Array.ConvertAll(ValueColumn, column => ResolveColumn(sheet, column, headerRow, used.FirstColumn, used.LastColumn, nameof(ValueColumn)));

        if (OutlineLevel < 1 || OutlineLevel > 7)
        {
            throw new PSArgumentOutOfRangeException(nameof(OutlineLevel), OutlineLevel, "Excel outline level must be between 1 and 7.");
        }

        var result = sheet.AddSubtotalSummary(new ExcelSubtotalOptions
        {
            HeaderRow = headerRow,
            DataStartRow = dataStartRow,
            DataEndRow = dataEndRow,
            GroupColumn = groupColumn,
            ValueColumns = valueColumns,
            SummaryStartRow = SummaryStartRow,
            Function = Function,
            IncludeHeaderRow = !NoHeader.IsPresent,
            IncludeGrandTotal = !NoGrandTotal.IsPresent,
            OutlineDetailRows = !NoOutline.IsPresent,
            HideDetailRows = HideDetailRows.IsPresent,
            OutlineLevel = (byte)OutlineLevel,
            LabelSuffix = LabelSuffix,
            GrandTotalLabel = GrandTotalLabel
        });

        if (PassThru.IsPresent)
        {
            WriteObject(result);
        }
    }

    private ExcelSheet ResolveSheet() => ExcelSheetResolver.ResolveTarget(this, Document, Sheet);

    private static (int FirstRow, int FirstColumn, int LastRow, int LastColumn) ResolveUsedRange(ExcelSheet sheet)
    {
        if (!ExcelA1.TryParseRange(sheet.UsedRange.Address, out int firstRow, out int firstColumn, out int lastRow, out int lastColumn))
        {
            throw new PSArgumentException("Unable to resolve the worksheet used range.");
        }

        return (firstRow, firstColumn, lastRow, lastColumn);
    }

    private static int ResolveColumn(ExcelSheet sheet, string value, int headerRow, int firstColumn, int lastColumn, string parameterName)
    {
        if (string.IsNullOrWhiteSpace(value))
        {
            throw new PSArgumentException("Column value cannot be empty.", parameterName);
        }

        string trimmed = value.Trim();
        if (int.TryParse(trimmed, out int index) && index > 0)
        {
            return index;
        }

        bool lettersOnly = true;
        for (int i = 0; i < trimmed.Length; i++)
        {
            if (!char.IsLetter(trimmed[i]))
            {
                lettersOnly = false;
                break;
            }
        }

        for (int column = firstColumn; column <= lastColumn; column++)
        {
            if (sheet.TryGetCellText(headerRow, column, out string header)
                && string.Equals(header, trimmed, StringComparison.OrdinalIgnoreCase))
            {
                return column;
            }
        }

        if (lettersOnly && trimmed.Length <= 3)
        {
            int letterIndex = ExcelA1.ColumnLettersToIndex(trimmed);
            if (letterIndex > 0 && letterIndex <= ExcelA1.MaxColumns)
            {
                return letterIndex;
            }
        }

        throw new PSArgumentException($"Unable to resolve column '{value}'. Use a column index, letter, or header name.", parameterName);
    }
}
