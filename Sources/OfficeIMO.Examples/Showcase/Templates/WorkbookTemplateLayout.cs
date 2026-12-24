using OfficeIMO.Excel;
using OfficeIMO.Excel.Pdf;

namespace OfficeIMO.Examples.Showcase.Templates;

/// <summary>
/// A column of a template table: its heading, the marker in the first row and its width. A marker such as
/// <c>{{Amount:number}}</c> or <c>{{Date:date}}</c> keeps the value a number or a date.
/// </summary>
internal sealed class WorkbookColumn(string heading, string marker, double width, bool right = false, string? format = null) {
    internal string Heading => heading;
    internal string Marker => marker;
    internal double Width => width;
    internal bool Right => right;
    internal string? Format => format;
}

/// <summary>
/// The sheet the workbook templates share: a title, facts about the document, totals, and a table that grows with its
/// entries. Row 7 holds the totals and row 10 the first entry.
/// </summary>
internal sealed class WorkbookTemplateLayout : IDisposable {
    internal const int EntryRow = 10;
    private const string Letters = "ABCDEFGH";
    private static readonly OfficeColor Accent = OfficeColor.Parse("1F4E5F"), Soft = OfficeColor.Parse("E8F0F2"),
        Muted = OfficeColor.Parse("55656D");
    private readonly WorkbookColumn[] _columns;

    internal WorkbookTemplateLayout(string path, string title, string table, params WorkbookColumn[] columns) {
        _columns = columns;
        Document = ExcelDocument.Create(path, new ExcelCreateOptions { Theme = OfficeTheme.Modern });
        Sheet = Document.AddSheet(title);
        Sheet.View.ShowGridlines = false;
        Sheet.Cell("A1").Value(title).FontSize(OfficeLength.Points(22)).Bold().Color(Accent);
        Sheet.RowHeight(1, OfficeLength.Points(36));

        string[] entry = columns.Select(column => column.Marker).ToArray();
        ExcelTable = Sheet.AddTable(new[] { entry },
            columns.Select((column, index) => (column.Heading, (Func<string[], object?>)(row => row[index]))).ToArray(),
            new ExcelTableOptions { Name = table, Style = ExcelTableStyle.TableStyleLight1, IncludeAutoFilter = false }, row: EntryRow - 1);
        string last = Letters[columns.Length - 1].ToString();
        Sheet.Range($"A9:{last}9").FillColor(Accent).Color(OfficeColor.White).Bold();
        Sheet.RowHeight(9, OfficeLength.Points(22));
        for (int index = 0; index < columns.Length; index++) {
            Sheet.ColumnWidth(index + 1, ExcelColumnWidth.Characters(columns[index].Width));
            string cells = $"{Letters[index]}9:{Letters[index]}10";
            Sheet.Range(cells).HorizontalAlignment(columns[index].Right ? ExcelHorizontalAlignment.Right : ExcelHorizontalAlignment.Left);
            if (columns[index].Format is { } format) Sheet.Range($"{Letters[index]}10:{Letters[index]}10").NumberFormat(format);
        }

        Sheet.PageSetup.PaperSize = ExcelPaperSize.A4;
        Sheet.PageSetup.FitToWidth = 1;
        Sheet.PageSetup.FitToHeight = 0;
    }

    internal ExcelDocument Document { get; }

    internal ExcelSheet Sheet { get; }

    internal ExcelTable ExcelTable { get; }

    /// <summary>A label and the value or marker beside it.</summary>
    internal void Fact(string label, string labelCell, string valueCell, string marker) {
        Sheet.Cell(labelCell).Value(label).Color(Muted);
        Sheet.Cell(valueCell).Value(marker).Bold();
        Sheet.Range($"{valueCell}:{valueCell}").HorizontalAlignment(ExcelHorizontalAlignment.Left);
    }

    /// <summary>A total above the table. It covers entries added later because the formula refers to the table by name.</summary>
    internal void Total(string label, string column, string? formula, string format, string? marker = null) {
        Sheet.Cell(column + "6").Value(label).Color(Muted);
        if (formula is null) Sheet.Cell(column + "7").Value(marker!); else Sheet.Cell(column + "7").Formula(formula);
        Sheet.Cell(column + "7").NumberFormat(format).Bold().FontSize(OfficeLength.Points(14)).Color(Accent);
        Sheet.Range($"{column}6:{column}7").HorizontalAlignment(ExcelHorizontalAlignment.Left);
    }

    internal void Save() {
        Sheet.Range($"A6:{Letters[_columns.Length - 1]}7").FillColor(Soft);
        Sheet.RowHeight(7, OfficeLength.Points(24));
        Document.Calculate();
        Document.Save();
    }

    /// <summary>Fills a template's facts and repeats its table row for every entry, then saves and renders the result.</summary>
    internal static void Fill(string folder, IDictionary<string, object?> facts, IEnumerable<IDictionary<string, object?>> entries) {
        using ExcelDocument document = ExcelDocument.Load(Path.Combine(folder, "template.xlsx"));
        ExcelSheet sheet = document.Sheets[0];
        sheet.ApplyTemplateRows(EntryRow, entries);
        sheet.ApplyTemplate(facts);
        document.Calculate();
        sheet.UsedRange.ToImage(new ExcelImageExportOptions { Gridlines = null })
            .Save(Path.Combine(folder, "preview.png"));
        document.Save(Path.Combine(folder, "example.xlsx"));
        document.SaveAsPdf(Path.Combine(folder, "preview.pdf"));
    }

    public void Dispose() => Document.Dispose();
}
