using System.Collections;
using System.Globalization;
using System.Management.Automation;
using System.Security;
using OfficeIMO;
using OfficeIMO.Excel;
using PSWriteOffice.Foundation;
using PSWriteOffice.Services;
using PSWriteOffice.Services.Excel;

namespace PSWriteOffice.Cmdlets.Excel;

/// <summary>Sets a cell value, formula, rich text, number format, fill, indent or protection.</summary>
/// <example>
/// <summary>Write a value to a cell</summary>
/// <code>New-OfficeExcel -Path .\Budget.xlsx {
///     ExcelSheet 'Summary' {
///         Set-OfficeExcelCell A1 'Budget 2027'
///     }
/// }</code>
/// <para>Writes a heading into A1 of the Summary sheet.</para>
/// </example>
/// <example>
/// <summary>Lay out a small calculation</summary>
/// <code>New-OfficeExcel -Path .\Estimates\Migration-Cost.xlsx {
///     ExcelSheet 'Estimate' {
///         Set-OfficeExcelCell A1 'Servers'
///         Set-OfficeExcelCell B1 42
///         Set-OfficeExcelCell A2 'Cost per server'
///         Set-OfficeExcelCell B2 1850 -NumberFormat '#,##0.00'
///         Set-OfficeExcelCell A3 'Total'
///         Set-OfficeExcelCell B3 -Formula '=B1*B2' -NumberFormat '#,##0.00' -BackgroundColor '#FEF3C7'
///     }
/// }</code>
/// <para>Writes labels, inputs and formulas for a cost estimate, formatting the result as currency.</para>
/// </example>
/// <example>
/// <summary>Write rich text into a cell</summary>
/// <code>Open-OfficeExcel -Path .\Reports\Status.xlsx {
///     ExcelSheet 'Summary' {
///         Set-OfficeExcelCell B2 {
///             ExcelText 'Status: ' -Bold
///             ExcelText 'On track' -Bold -Color Success
///         }
///     }
/// }</code>
/// <para>Passes a block of text runs as the value, so one cell mixes bold and coloured text.</para>
/// </example>
/// <example>
/// <summary>Leave input cells editable on a protected sheet</summary>
/// <code>New-OfficeExcel -Path .\Estimates\Quote.xlsx {
///     ExcelSheet 'Quote' {
///         Set-OfficeExcelCell A1 'Quantity'
///         Set-OfficeExcelCell B1 10 -Unlocked -BackgroundColor '#FFF2CC'
///         Set-OfficeExcelCell A2 'Total'
///         Set-OfficeExcelCell B2 -Formula '=B1*125' -HideFormula
///         Protect-OfficeExcelSheet
///     }
/// }</code>
/// <para>Users can change the quantity in B1, while B2 stays locked and its formula is hidden from the formula bar.</para>
/// </example>
[Cmdlet(VerbsCommon.Set, "OfficeExcelCell", DefaultParameterSetName = "Address")]
[OutputType(typeof(ExcelCell))]
public sealed class SetOfficeExcelCellCommand : PSCmdlet {
    /// <summary>A1 address of the target cell.</summary>
    [Parameter(ParameterSetName = "Address", Mandatory = true, Position = 0)]
    public string Address { get; set; } = null!;

    /// <summary>Value or values consumed by the selected operation.</summary>
    [Parameter(Position = 1)]
    public object? Value { get; set; }

    /// <summary>Formula text (without leading =).</summary>
    [Parameter()]
    public string? Formula { get; set; }

    /// <summary>Caller-owned workbook; omission uses the enclosing Excel content block.</summary>
    [Parameter(ValueFromPipeline = true)]
    public ExcelDocument? Document { get; set; }

    /// <summary>Worksheet name, one-based position or native worksheet object. Multi-sheet commands also accept wildcard names.</summary>
    [Parameter()]
    [OfficeSheetTransformation]
    public OfficeSheetSelector? Sheet { get; set; }

    /// <summary>Number format code to apply.</summary>
    [Parameter()]
    public string? NumberFormat { get; set; }

    /// <summary>Cell fill colour expressed as a literal OfficeColor or theme role.</summary>
    [Parameter()]
    [OfficeColorTransformation]
    [ArgumentCompleter(typeof(OfficeColorCompleter))]
    public OfficeColor? BackgroundColor { get; set; }

    /// <summary>Fill pattern drawn in PatternColor over BackgroundColor; Solid (the default) fills with BackgroundColor.</summary>
    [Parameter()]
    public ExcelPatternType? Pattern { get; set; }

    /// <summary>Colour of the fill pattern; omission leaves Excel's automatic colour.</summary>
    [Parameter()]
    [OfficeColorTransformation]
    [ArgumentCompleter(typeof(OfficeColorCompleter))]
    public OfficeColor? PatternColor { get; set; }

    /// <summary>Indent level from 0 to 250; zero removes the indent.</summary>
    [Parameter()]
    [ValidateRange(0, 250)]
    public int? Indent { get; set; }

    /// <summary>Unlocks the cell so it stays editable when the sheet is protected; -Unlocked:$false locks it again.</summary>
    [Parameter()]
    public SwitchParameter Unlocked { get; set; }

    /// <summary>Hides the cell formula while the sheet is protected; -HideFormula:$false shows it again.</summary>
    [Parameter()]
    public SwitchParameter HideFormula { get; set; }

    /// <summary>First fill colour; GradientTo is required with it.</summary>
    [Parameter()]
    [OfficeColorTransformation]
    [ArgumentCompleter(typeof(OfficeColorCompleter))]
    public OfficeColor? GradientFrom { get; set; }

    /// <summary>Second fill colour; GradientFrom is required with it.</summary>
    [Parameter()]
    [OfficeColorTransformation]
    [ArgumentCompleter(typeof(OfficeColorCompleter))]
    public OfficeColor? GradientTo { get; set; }

    /// <summary>Linear fill angle in degrees.</summary>
    [Parameter()]
    public double? GradientAngle { get; set; }

    /// <summary>Emits the native result after the operation.</summary>
    [Parameter()]
    public SwitchParameter PassThru { get; set; }

    /// <summary>1-based row index.</summary>
    [Parameter(ParameterSetName = "Coordinates", Mandatory = true)]
    public int? Row { get; set; }

    /// <summary>1-based column index.</summary>
    [Parameter(ParameterSetName = "Coordinates", Mandatory = true)]
    public object? Column { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        if (GradientFrom.HasValue != GradientTo.HasValue) throw new PSArgumentException("Supply both GradientFrom and GradientTo.");
        var sheet = ExcelSheetResolver.ResolveTarget(this, Document, Sheet);
        var (row, column) = ExcelHostHelpers.ResolveCellAddress(Row, Column == null ? null : ExcelCommandTargets.Column(Column), Address);
        var cell = sheet.Cell(row, column);
        object? value = OfficeArgumentValue.Unwrap(Value);
        if (value is ScriptBlock content) cell.RichText(ExcelRichTextRunService.ReadContent(content));
        else if (value is ExcelRichTextRun run) cell.RichText(run);
        else if (value is IEnumerable sequence && value is not string && sequence.Cast<object>().Select(OfficeArgumentValue.Unwrap).ToArray() is var items && items.Length > 0 && items.All(item => item is ExcelRichTextRun)) cell.RichText(items.Cast<ExcelRichTextRun>());
        else if (MyInvocation.BoundParameters.ContainsKey(nameof(Value))) cell.Value(PowerShellObjectNormalizer.NormalizeCellValueForTable(value) ?? string.Empty);
        if (Formula != null) cell.Formula(Formula);
        if (NumberFormat != null) cell.NumberFormat(NumberFormat);
        if (Pattern.HasValue && !BackgroundColor.HasValue) throw new PSArgumentException("Supply BackgroundColor with Pattern.");
        if (BackgroundColor.HasValue) cell.FillColor(BackgroundColor.Value, Pattern ?? ExcelPatternType.Solid, PatternColor);
        if (Indent.HasValue) cell.Indent(Indent.Value);
        if (OfficeSwitch.Get(MyInvocation.BoundParameters, nameof(Unlocked)) is bool unlocked) cell.Locked(!unlocked);
        if (OfficeSwitch.Get(MyInvocation.BoundParameters, nameof(HideFormula)) is bool hideFormula) cell.FormulaHidden(hideFormula);
        if (GradientFrom.HasValue) cell.GradientFill(GradientFrom.Value, GradientTo!.Value, GradientAngle ?? 0);
        if (PassThru) WriteObject(cell);
    }

}
