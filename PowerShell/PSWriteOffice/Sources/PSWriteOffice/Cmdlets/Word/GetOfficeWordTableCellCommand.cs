using System.Management.Automation;
using OfficeIMO.Word;

namespace PSWriteOffice.Cmdlets.Word;

/// <summary>Gets cells from an OfficeIMO Word table.</summary>
/// <example>
///   <summary>Read a specific status cell from the first table.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>$table = Get-OfficeWordTable -Path .\Report.docx | Select-Object -First 1
/// $cell = $table | Get-OfficeWordTableCell -Row 1 -Column 2
/// $cell.Paragraphs |
///     Select-Object -Property Text</code>
///   <para>Gets a one-based table cell from an OfficeIMO table object and inspects its paragraphs.</para>
/// </example>
/// <example>
///   <summary>Read the header row.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>$doc = Open-OfficeWord -Path .\Projects\Northwind-Risks.docx -ReadOnly
/// $table = Get-OfficeWordTable -Document $doc | Select-Object -First 1
/// Get-OfficeWordTableCell -Table $table -Row 1 | Select-Object -Property Text
/// Close-OfficeWord -Document $doc</code>
///   <para>Returns the cells of row 1 so a script can check the column names before importing.</para>
/// </example>
[Cmdlet(VerbsCommon.Get, "OfficeWordTableCell", DefaultParameterSetName = "Default")]
[OutputType(typeof(WordTableCell))]
public sealed class GetOfficeWordTableCellCommand : PSCmdlet
{
    /// <summary>Table to inspect.</summary>
    [Parameter(Mandatory = true, ValueFromPipeline = true, Position = 0, ParameterSetName = "Default")]
    public WordTable Table { get; set; } = null!;

    /// <summary>Optional one-based row index.</summary>
    [Parameter]
    [ValidateRange(1, int.MaxValue)]
    public int? Row { get; set; }

    /// <summary>Optional one-based column index.</summary>
    [Parameter]
    [ValidateRange(1, int.MaxValue)]
    public int? Column { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord()
    {
        if (Table == null)
        {
            return;
        }

        WriteObject(ResolveCells(), enumerateCollection: true);
    }

    private IEnumerable<WordTableCell> ResolveCells()
    {
        if (Row.HasValue && Row.Value > Table.RowCount)
        {
            throw new PSArgumentOutOfRangeException(nameof(Row), Row.Value, $"Table contains {Table.RowCount} rows.");
        }

        if (Row.HasValue)
        {
            var row = Table.Rows[Row.Value - 1];
            if (Column.HasValue)
            {
                if (Column.Value > row.CellCount)
                {
                    throw new PSArgumentOutOfRangeException(nameof(Column), Column.Value, $"Row {Row.Value} contains {row.CellCount} cells.");
                }

                yield return row.Cells[Column.Value - 1];
                yield break;
            }

            foreach (var cell in row.Cells)
            {
                yield return cell;
            }
            yield break;
        }

        foreach (var row in Table.Rows)
        {
            if (Column.HasValue)
            {
                if (Column.Value <= row.CellCount)
                {
                    yield return row.Cells[Column.Value - 1];
                }
                continue;
            }

            foreach (var cell in row.Cells)
            {
                yield return cell;
            }
        }
    }
}
