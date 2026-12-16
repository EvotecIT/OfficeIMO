using System.Management.Automation;
using OfficeIMO.PowerPoint;
using PSWriteOffice.Foundation;
using PSWriteOffice.Services.PowerPoint;

namespace PSWriteOffice.Cmdlets.PowerPoint;

/// <summary>Sets the text, content or spans of a cell in an existing PowerPoint table.</summary>
/// <para>
/// Accepts a <see cref="PowerPointTable"/> or a <see cref="PowerPointShapeInfo"/> record whose shape is a
/// table. Row and column coordinates are one-based. Use
/// this after <c>Get-OfficePowerPointShape -Kind Table</c> when a script needs to update a specific
/// cell inside a deck that already exists.
/// </para>
/// <example>
///   <summary>Update a cell in a found table.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>Get-OfficePowerPointShape -Document $ppt -Text 'Metric' -Kind Table |
///     Set-OfficePowerPointTableCell -Row 2 -Column 2 -Text 'Ready'</code>
///   <para>Accepts a PowerPoint table or table shape metadata and updates a one-based table cell.</para>
/// </example>
/// <example>
///   <summary>Update a state cell after locating a readiness table.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>$table = Get-OfficePowerPointShape -Document $ppt -Text 'Risk' -Kind Table | Select-Object -First 1
/// $table | Set-OfficePowerPointTableCell -Row 2 -Column 2 -Text 'Mitigating'</code>
///   <para>Uses the table found by text content and updates the second row, second column.</para>
/// </example>
[Cmdlet(VerbsCommon.Set, "OfficePowerPointTableCell", DefaultParameterSetName = "Text")]
[OutputType(typeof(PowerPointTableCell))]
public sealed class SetOfficePowerPointTableCellCommand : PSCmdlet
{
    private const string ParameterSetText = "Text";
    private const string ParameterSetContent = "Content";

    /// <summary>PowerPoint table or table shape info returned by <c>Get-OfficePowerPointShape</c>.</summary>
    [Parameter(Mandatory = true, ValueFromPipeline = true, Position = 0)]
    public object Table { get; set; } = null!;

    /// <summary>One-based row number.</summary>
    [Parameter(Mandatory = true)]
    [ValidateRange(1, int.MaxValue)]
    public int Row { get; set; }

    /// <summary>One-based column number.</summary>
    [Parameter(Mandatory = true)]
    [ValidateRange(1, int.MaxValue)]
    public int Column { get; set; }

    /// <summary>Replacement cell text. A null value clears the cell.</summary>
    [Parameter(ParameterSetName = ParameterSetText)]
    [AllowNull]
    public string? Text { get; set; }

    /// <summary>Replacement rich paragraphs and runs, using PowerPointParagraph and PowerPointText.</summary>
    [Parameter(Mandatory = true, ParameterSetName = ParameterSetContent), ValidateNotNull]
    public ScriptBlock? Content { get; set; }

    /// <summary>Number of columns the cell spans, counting itself; the cells to its right merge into it.</summary>
    [Parameter, ValidateRange(1, int.MaxValue)]
    public int? ColumnSpan { get; set; }

    /// <summary>Number of rows the cell spans, counting itself; the cells below merge into it.</summary>
    [Parameter, ValidateRange(1, int.MaxValue)]
    public int? RowSpan { get; set; }

    /// <summary>Emit the updated table cell for additional OfficeIMO-level edits.</summary>
    [Parameter]
    public SwitchParameter PassThru { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord()
    {
        var table = ResolveTable(Table);
        if (Row > table.Rows.Count)
        {
            throw new PSArgumentOutOfRangeException(nameof(Row), Row, $"Table contains {table.Rows.Count} rows.");
        }

        if (Column > table.Columns.Count)
        {
            throw new PSArgumentOutOfRangeException(nameof(Column), Column, $"Table contains {table.Columns.Count} columns.");
        }

        if ((ColumnSpan ?? 1) > 1 || (RowSpan ?? 1) > 1)
        {
            table.MergeCells(Row - 1, Column - 1, Row - 2 + (RowSpan ?? 1), Column - 2 + (ColumnSpan ?? 1), clearMergedContent: false);
        }

        var cell = table.GetCell(Row - 1, Column - 1);
        if (ParameterSetName == ParameterSetContent)
        {
            var slide = table.OwnerSlide ?? throw new PSArgumentException("The table has no owning slide.", nameof(Table));
            var document = slide.OwnerDocument ?? throw new PSArgumentException("The table has no owning document.", nameof(Table));
            cell.Text = string.Empty;
            cell.Paragraphs[0].ClearInlineContent();
            using (OfficeDocumentContext.Push(document))
            using (OfficeDocumentContext.Push(new PowerPointTextScope(document, slide, cell))) Content!.Invoke();
        }
        else if (MyInvocation.BoundParameters.ContainsKey(nameof(Text)))
        {
            cell.Text = Text ?? string.Empty;
        }

        if (PassThru.IsPresent)
        {
            WriteObject(cell);
        }
    }

    private static PowerPointTable ResolveTable(object input)
    {
        if (input is PSObject psObject)
        {
            input = psObject.BaseObject;
        }

        return input switch
        {
            PowerPointTable table => table,
            PowerPointShapeInfo { Shape: PowerPointTable table } => table,
            _ => throw new PSArgumentException("Input object must be a PowerPoint table or shape info for a table.", nameof(Table))
        };
    }
}
