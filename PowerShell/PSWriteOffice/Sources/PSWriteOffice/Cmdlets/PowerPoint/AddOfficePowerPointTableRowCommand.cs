using System.Collections;
using System.Management.Automation;
using OfficeIMO.PowerPoint;
using PSWriteOffice.Services.PowerPoint;
using PSWriteOffice.Services.Table;

namespace PSWriteOffice.Cmdlets.PowerPoint;

/// <summary>Appends or inserts a row in an existing PowerPoint table.</summary>
/// <para>
/// Accepts a <see cref="PowerPointTable"/> or a <see cref="PowerPointShapeInfo"/> record whose shape is a
/// table. Values can be scalars, arrays, dictionaries, or PowerShell objects; arrays and object
/// properties are expanded across table cells. The new row is cloned from an existing template row so
/// table formatting, borders, and style choices are preserved.
/// </para>
/// <example>
///   <summary>Find a table and append a row.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>Get-OfficePowerPointShape -Document $ppt -Text 'Metric' -Kind Table |
///     Add-OfficePowerPointTableRow -InputObject 'Latency', 'Ready'</code>
///   <para>Accepts a PowerPoint table or table shape metadata and writes the supplied values into the new row.</para>
/// </example>
/// <example>
///   <summary>Insert a row above the first data row using a template row.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>$shape = Get-OfficePowerPointShape -Document $ppt -Text 'Metric' -Kind Table | Select-Object -First 1
/// $shape | Add-OfficePowerPointTableRow -Position 2 -TemplateRow 2 -InputObject ([ordered]@{
///     Metric = 'Documentation'
///     State  = 'Ready'
/// })</code>
///   <para>Resolves the table from shape metadata, inserts a formatted row at position 2, and maps values across cells.</para>
/// </example>
[Cmdlet(VerbsCommon.Add, "OfficePowerPointTableRow", DefaultParameterSetName = "Table")]
[OutputType(typeof(PowerPointTableRow))]
[Alias("PowerPointTableRow")]
public sealed class AddOfficePowerPointTableRowCommand : PSCmdlet
{
    /// <summary>PowerPoint table or table shape info returned by <c>Get-OfficePowerPointShape</c>.</summary>
    [Parameter(Mandatory = true, ValueFromPipeline = true, Position = 0, ParameterSetName = "Table")]
    public object Table { get; set; } = null!;

    /// <summary>Values to write into the new row. Arrays, dictionaries, and objects are expanded across cells.</summary>
    [Parameter(Position = 1)]
    [AllowNull]
    public object? InputObject { get; set; }

    /// <summary>Optional one-based template row to clone. Defaults to the last existing row.</summary>
    [Parameter, ValidateRange(1, int.MaxValue)]
    public int? TemplateRow { get; set; }

    /// <summary>Optional one-based position where the row should be inserted. Defaults to appending at the end.</summary>
    [Parameter, ValidateRange(1, int.MaxValue)]
    public int? Position { get; set; }

    /// <summary>Emit the created row for additional OfficeIMO-level edits.</summary>
    [Parameter]
    public SwitchParameter PassThru { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord()
    {
        var table = ResolveTable(Table);
        if (TemplateRow.HasValue && TemplateRow.Value > table.Rows.Count)
            throw new PSArgumentOutOfRangeException(nameof(TemplateRow), TemplateRow, $"Table contains {table.Rows.Count} rows.");
        if (Position.HasValue && Position.Value - 1 > table.Rows.Count)
            throw new PSArgumentOutOfRangeException(nameof(Position), Position, $"Insert position must be between 1 and {table.Rows.Count + 1}.");
        var values = ExpandValues(InputObject);
        if (table.Rows.Count > 0)
        {
            ValidateValues(values, table.Columns.Count);
        }

        PowerPointTableRow row;
        int rowIndex;
        if (table.Rows.Count == 0)
        {
            table.AddRow(Position - 1);
            row = table.GetRow(0);
            rowIndex = 0;
        }
        else
        {
            var templateRowIndex = TemplateRow.HasValue ? TemplateRow.Value - 1 : table.Rows.Count - 1;
            row = table.AddRowFromTemplate(templateRowIndex, Position - 1, clearText: true);
            rowIndex = Position.HasValue ? Position.Value - 1 : table.Rows.Count - 1;
        }

        var occupiedColumns = new bool[row.Cells.Count];
        var valueIndex = 0;
        for (var column = 0; column < row.Cells.Count; column++)
        {
            if (occupiedColumns[column])
            {
                continue;
            }

            var cell = row.GetCell(column);
            if (valueIndex < values.Count)
            {
                var columnSpan = ApplyValue(table, rowIndex, cell, values[valueIndex++], column, row.Cells.Count);
                for (var offset = 1; offset < columnSpan && column + offset < occupiedColumns.Length; offset++)
                {
                    occupiedColumns[column + offset] = true;
                }
            }
            else
            {
                cell.Text = string.Empty;
            }
        }

        if (PassThru.IsPresent)
        {
            WriteObject(row);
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

    private static IReadOnlyList<object?> ExpandValues(object? value)
    {
        if (value == null)
        {
            return Array.Empty<object?>();
        }

        if (value is PSObject psObject)
        {
            if (psObject.BaseObject is IDictionary dictionary)
            {
                return ExpandDictionary(dictionary);
            }

            if (psObject.BaseObject is not string && psObject.BaseObject is IEnumerable enumerable)
            {
                return ExpandEnumerable(enumerable);
            }

            var properties = psObject.Properties
                .Where(property => property.MemberType is PSMemberTypes.NoteProperty or PSMemberTypes.Property)
                .Select(property => property.Value)
                .ToArray();
            if (properties.Length > 0)
            {
                return properties;
            }

            return new object?[] { psObject.BaseObject };
        }

        if (value is IDictionary dict)
        {
            return ExpandDictionary(dict);
        }

        if (value is not string && value is IEnumerable list)
        {
            return ExpandEnumerable(list);
        }

        return new object?[] { value };
    }

    private static IReadOnlyList<object?> ExpandDictionary(IDictionary dictionary)
    {
        var values = new List<object?>(dictionary.Count);
        foreach (DictionaryEntry entry in dictionary)
        {
            values.Add(entry.Value);
        }
        return values;
    }

    private static IReadOnlyList<object?> ExpandEnumerable(IEnumerable enumerable)
    {
        var values = new List<object?>();
        foreach (var item in enumerable)
        {
            values.Add(item);
        }
        return values;
    }

    private static string ConvertValue(object? value)
    {
        return value == null ? string.Empty : LanguagePrimitives.ConvertTo<string>(value) ?? string.Empty;
    }

    private static void ValidateValues(IReadOnlyList<object?> values, int columnCount)
    {
        var occupiedColumns = new bool[columnCount];
        var valueIndex = 0;
        for (var column = 0; column < columnCount && valueIndex < values.Count; column++)
        {
            if (occupiedColumns[column])
            {
                continue;
            }

            if (values[valueIndex] != null && OfficeTableSpecParser.TryCreateCell(values[valueIndex], out var spec))
            {
                ValidateSpan(spec, column, columnCount);
                PowerPointTableCellSpecService.Validate(spec);
                for (var offset = 1; offset < spec.ColumnSpan && column + offset < occupiedColumns.Length; offset++)
                {
                    occupiedColumns[column + offset] = true;
                }
            }

            valueIndex++;
        }
    }

    private static int ApplyValue(PowerPointTable table, int rowIndex, PowerPointTableCell cell, object? value, int column, int columnCount)
    {
        if (value != null && OfficeTableSpecParser.TryCreateCell(value, out var spec))
        {
            ValidateSpan(spec, column, columnCount);
            PowerPointTableCellSpecService.Apply(cell, spec);
            if (spec.HasSpan)
            {
                table.MergeCells(rowIndex, column, rowIndex, column + spec.ColumnSpan - 1, clearMergedContent: false);
            }

            return spec.ColumnSpan;
        }

        cell.Text = ConvertValue(value);
        return 1;
    }

    private static void ValidateSpan(OfficeTableCellSpec spec, int column, int columnCount)
    {
        if (spec.RowSpan > 1)
        {
            throw new PSArgumentException("Add-OfficePowerPointTableRow cannot apply RowSpan values because it creates one physical row.", nameof(InputObject));
        }

        if (column + spec.ColumnSpan > columnCount)
        {
            throw new PSArgumentException($"ColumnSpan {spec.ColumnSpan} at column {column} exceeds the table width of {columnCount}.", nameof(InputObject));
        }
    }
}
