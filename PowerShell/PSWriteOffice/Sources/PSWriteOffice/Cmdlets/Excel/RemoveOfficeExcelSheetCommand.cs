using System.Management.Automation;
using OfficeIMO.Excel;
using PSWriteOffice.Foundation;
using PSWriteOffice.Services.Excel;

namespace PSWriteOffice.Cmdlets.Excel;

/// <summary>Removes a worksheet from a workbook.</summary>
/// <para>Uses the explicit or enclosing live workbook. Save it explicitly to persist the change.</para>
/// <example>
/// <summary>Remove a scratch sheet</summary>
/// <code>Open-OfficeExcel -Path .\Reports\Q3-Sales.xlsx {
///     Remove-OfficeExcelSheet -Sheet Scratch
/// }</code>
/// <para>Deletes the Scratch worksheet and saves the workbook when the block completes.</para>
/// </example>
/// <example>
/// <summary>Drop last year's monthly sheets</summary>
/// <code>$book = Open-OfficeExcel -Path .\Reports\Tickets.xlsx
/// $book.Sheets | Where-Object Name -like '2025-*' | ForEach-Object { Remove-OfficeExcelSheet -Document $book -Sheet $_ }
/// Save-OfficeExcel -Document $book
/// Close-OfficeExcel -Document $book</code>
/// <para>Removes every sheet whose name starts with 2025- from a workbook kept open.</para>
/// </example>
[Cmdlet(VerbsCommon.Remove, "OfficeExcelSheet", DefaultParameterSetName = "Default", SupportsShouldProcess = true)]
[OutputType(typeof(void))]
public sealed class RemoveOfficeExcelSheetCommand : OfficeDocumentCmdlet<ExcelDocument> {
    /// <summary>Worksheet name, one-based position or native worksheet to remove.</summary>
    [Parameter(ParameterSetName = "Default", Mandatory = true, Position = 0)]
    [OfficeSheetTransformation, ValidateNotNull]
    public OfficeSheetSelector Sheet { get; set; } = null!;

    /// <inheritdoc />
    protected override void ProcessRecord() {
        try {
            ExcelSheet sheet = ExcelSheetResolver.ResolveTarget(this, Document, Sheet);
            if (!ShouldProcess(sheet.Name, "Remove worksheet")) return;
            sheet.Document.RemoveSheet(sheet.Name);
        } catch (ArgumentException error) { InvalidArgument(error, Document); }
        catch (Exception error) when (error is not (PipelineStoppedException or ActionPreferenceStopException)) {
            ItemError(error, "excel-sheet-remove-failed", Document);
        }
    }
}
