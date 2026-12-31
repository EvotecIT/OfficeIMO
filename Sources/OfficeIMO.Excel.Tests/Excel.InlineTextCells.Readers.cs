using System.Globalization;
using OfficeIMO.Excel;
using OfficeIMO.Excel.Csv;
using OfficeIMO.Excel.Html;
using OfficeIMO.Excel.Pdf;
using Xunit;

namespace OfficeIMO.Tests;

public sealed partial class ExcelInlineTextCellTests {
    // The text cells of the sheet the readers share: how the file spells each and the text it stands for.
    private static readonly (string Markup, string Text)[] ReaderTexts = {
        ("<t>Name</t>", "Name"),
        ("<t>line_x000D_break</t>", "line\rbreak"),
        ("<t>_x005F_x000D_ literal</t>", "_x000D_ literal"),
        ("<t xml:space=\"preserve\">  both ends  </t>", "  both ends  "),
        ("<t> unmarked </t>", " unmarked "),
        ("<t/>", string.Empty),
        ("<t>12.5</t>", "12.5"),
        ("<t>&lt;b&gt; &amp; żółw</t>", "<b> & żółw"),
        ("<t>line_x000D_break</t>", "line\rbreak")
    };

    private const int OverlongLength = 32_800;

    private static readonly Dictionary<string, Func<ExcelDocument, object>> Readers = new() {
        ["values"] = document => Dump(document),
        ["data reader"] = document => {
            using var reader = document.Sheets[0].CreateDataReader();
            var values = new List<object>();
            while (reader.Read()) for (int column = 0; column < reader.FieldCount; column++) values.Add(reader.GetValue(column));
            return values;
        },
        ["find"] = document => ReaderTexts.Select(item => document.Sheets[0].FindFirst(item.Text)).Append(document.Sheets[0].FindFirst("x000D")),
        ["replace"] = document => new object[] { document.Sheets[0].ReplaceAll("\r", "|"), document.Sheets[0].ReplaceAll("b", "ß"), Dump(document) },
        ["text case"] = document => { document.Sheets[0].UsedRange.TransformTextCase(OfficeIMO.Drawing.OfficeTextCase.Uppercase); return Dump(document); },
        ["sort"] = document => { document.Sheets[0].SortUsedRangeByHeader("Name", ascending: false); return Dump(document); },
        ["sort range"] = document => { document.Sheets[0].Range("A1:C9").SortByColumn(1); return Dump(document); },
        ["filter"] = document => {
            document.Sheets[0].Range("A1:C9").AutoFilter().Column("Name").Contains("both ends");
            return Saved(document);
        },
        ["table"] = document => { document.Sheets[0].AddTable("A1:C9", name: "Items"); return document.GetTables().Single().Columns.Select(column => column.Name).Append(Saved(document)); },
        ["formulas"] = document => {
            ExcelSheet sheet = document.Sheets[0];
            string[] formulas = {
                "LEN(A2)", "LEN(A4)", "LEN(A5)", "LEN(A6)", "LEN(C2)", "CODE(MID(A2,5,1))", "A3&\"|\"&A4", "A7*2", "COUNTA(A1:A9)", "COUNTBLANK(A1:A9)",
                "COUNTIF(A1:A9,A2)", "MATCH(\"  both ends  \",A1:A9,0)", "VLOOKUP(A8,A1:B9,2,FALSE)", "SUM(A1:B9)", "ISTEXT(A7)", "ISBLANK(A6)", "EXACT(A2,A9)"
            };
            for (int index = 0; index < formulas.Length; index++) sheet.Cell(index + 1, 5).Formula(formulas[index]);
            document.Calculate();
            return formulas.Select((_, index) => sheet.Cell(index + 1, 5).GetValue().Value);
        },
        ["pivot"] = document => {
            ExcelSheet output = document.AddSheet("Pivot");
            output.AddPivotTable(document.Sheets[0], "A1:B9", "A3", new ExcelPivotTableOptions {
                Name = "ByName", RowFields = new List<string> { "Name" }, DataFields = new List<ExcelPivotDataField> { new("Amount") }
            });
            output.MaterializePivotTable("ByName");
            return Dump(document, sheet: 1);
        },
        ["validation"] = document => {
            document.Sheets[0].Range("G1:G2").Validation().ListRange("$A$1:$A$9");
            return document.ValidateDocument().ToList().ConvertAll(issue => issue.Description).Append(document.ToHtml());
        },
        ["comparison"] = document => {
            using ExcelDocument same = LoadReaderSheet(compactRows: true, overlong: false);
            using ExcelDocument other = LoadReaderSheet(compactRows: false, overlong: false);
            other.Sheets[0].Cell(2, 1).Value("line_x000D_break");
            return new[] { same, other }.Select(right => document.CompareWorkbook(right).Differences
                .Select(item => string.Join("|", item.Category, item.Address, item.LeftValue, item.RightValue)).ToArray()).ToArray();
        },
        ["conditional format"] = document => {
            document.Sheets[0].Range("A2:A9").ConditionalFormat().DuplicateValues(OfficeColor.Red);
            document.Sheets[0].Range("A2:A9").ConditionalFormat().Text(ExcelConditionalFormatType.ContainsText, "\r", OfficeColor.Blue);
            return Image(document);
        },
        ["html"] = document => document.ToHtml(),
        ["csv"] = document => document.Sheets[0].ToCsv(),
        ["pdf"] = document => {
            using var output = new MemoryStream();
            document.SaveAsPdf(output, new ExcelPdfExportOptions { LossPolicy = OfficeLossPolicy.Report });
            return Convert.ToBase64String(output.ToArray());
        },
        ["image"] = Image,
        ["fit columns"] = document => { document.Sheets[0].AutoFitColumns(); return Saved(document); },
        ["fit formatted empty text"] = document => {
            document.Sheets[0].Range("A6:A9").AutoFilter();
            document.Sheets[0].Cell(6, 1).NumberFormat("\"Reference of the whole order \"@");
            document.Sheets[0].AutoFitColumns();
            return Saved(document);
        },
        ["fit rows"] = document => { document.Sheets[0].Range("A1:C9").Cell(2, 1).WrapText(); document.Sheets[0].AutoFitRows(); return Saved(document); },
        ["used range"] = document => new object[] {
            document.Sheets[0].UsedRange.Address, document.Sheets[0].TrimBlankEnd("A1:C10", CancellationToken.None), document.Sheets[0].MeasureStoredCells()
        },
        ["inspection"] = document => document.Inspect().Worksheets.Single().Cells.Select(cell => $"{cell.Row},{cell.Column}={cell.Value}").Append(document.InspectAccessibility().Findings.Count.ToString()),
        ["copy"] = document => {
            return new[] { ExcelWorksheetCopyMode.Values, ExcelWorksheetCopyMode.Package }.Select(mode => {
                using ExcelDocument target = ExcelDocument.Create();
                target.AddSheet("First");
                target.ImportSheet(document.Sheets[0], "Copy", options: new ExcelSheetImportOptions { CopyMode = mode });
                return new object[] { Dump(target, sheet: 1), Saved(target) };
            }).ToArray();
        },
        ["external link cache"] = document => Enumerable.Range(1, 9).Select(row => {
            document.Sheets[0].TryReadCachedCellValue(row, 1, out string? text, out ExcelCellValueType? type);
            return type + ":" + text;
        }),
        ["spreadsheet xml"] = document => Converted(document, ExcelFileFormat.SpreadsheetMl2003),
        ["xls"] = document => Converted(document, ExcelFileFormat.Xls),
        ["xlsb"] = document => Converted(document, ExcelFileFormat.Xlsb),
        ["xlsx"] = document => { document.Sheets[0].Cell(12, 1).Value(1d); return Saved(document); }
    };

    public static TheoryData<string, bool> ReaderCases() {
        var cases = new TheoryData<string, bool>();
        foreach (string reader in Readers.Keys) {
            cases.Add(reader, false);
            cases.Add(reader, true);
        }
        return cases;
    }

    [Theory]
    [MemberData(nameof(ReaderCases))]
    public void Compact_inline_text_reads_as_the_cells_of_an_xml_tree(string reader, bool overlong) =>
        Assert.Equal(ReadWith(Readers[reader], compactRows: false, overlong), ReadWith(Readers[reader], compactRows: true, overlong));

    [Fact]
    public void Compact_inline_text_decodes_escapes_and_keeps_spaces() {
        using ExcelDocument document = LoadReaderSheet(compactRows: true, overlong: true);
        ExcelSheet sheet = document.Sheets[0];

        Assert.Equal(ReaderTexts.Select(item => item.Text), Enumerable.Range(1, ReaderTexts.Length).Select(row => sheet.Cell(row, 1).GetValue<string>()));
        Assert.Equal(OverlongLength, sheet.Cell(2, 3).GetValue<string>()!.Length);
        Assert.All(sheet.GetOrCreateSheetData().Rows, row => Assert.Empty(row.MarkupCellsBesideStoredFormulas));
    }

    private static string ReadWith(Func<ExcelDocument, object> reader, bool compactRows, bool overlong) {
        using ExcelDocument document = LoadReaderSheet(compactRows, overlong);
        Assert.Equal(compactRows, document.Sheets[0].GetOrCreateSheetData().UsesCompactRows);
        try {
            return Text(reader(document));
        } catch (Exception exception) when (overlong && exception is not Xunit.Sdk.XunitException) {
            // A format or an edit may refuse text past Excel's limit; both forms of the cell refuse it alike.
            return exception.GetType().Name + ": " + exception.Message;
        }
    }

    private static ExcelDocument LoadReaderSheet(bool compactRows, bool overlong) {
        string attribute = compactRows ? string.Empty : TreeOnlyRow;
        string rows = string.Concat(ReaderTexts.Select((item, index) => {
            int row = index + 1;
            string note = row == 1 ? "<t>Note</t>" : row == 2 && overlong ? "<t>" + new string('n', OverlongLength) + "</t>" : $"<t>note {row}</t>";
            string amount = row == 1 ? "<c r=\"B1\" t=\"inlineStr\"><is><t>Amount</t></is></c>" : $"<c r=\"B{row}\"><v>{row}</v></c>";
            return $"<row r=\"{row}\"{attribute}><c r=\"A{row}\" t=\"inlineStr\"><is>{item.Markup}</is></c>{amount}<c r=\"C{row}\" t=\"inlineStr\"><is>{note}</is></c></row>";
        }));
        return ExcelDocument.Load(new MemoryStream(Package(rows, string.Empty)));
    }

    private static object Dump(ExcelDocument document, int sheet = 0) {
        ExcelSheet source = document.Sheets[sheet];
        var cells = new List<object>();
        for (int row = 1; row <= 16; row++) {
            for (int column = 1; column <= 3; column++) {
                ExcelCell cell = source.Cell(row, column);
                bool found = source.TryGetCellText(row, column, out string text);
                source.TryGetCellValueSnapshot(row, column, out ExcelNativeCellValueInfo? native);
                ExcelCellData value = cell.GetValue();
                cells.Add(string.Join("|", row, column, found, text, cell.GetValue<string>(), value.Kind, value.Value, value.CachedText,
                    cell.GetFormattedText(CultureInfo.InvariantCulture), native?.Kind, native?.Text, native?.RawValue, native?.OpenXmlType, cell.GetRichText().Count));
            }
        }
        return cells;
    }

    private static object Image(ExcelDocument document) => Convert.ToBase64String(
        document.Sheets[0].Range("A1:C9").ToImage(new ExcelImageExportOptions { Format = OfficeImageExportFormat.Svg }).Bytes);

    // The tree form carries an attribute on its rows, which the comparison leaves out.
    private static string Saved(ExcelDocument document) {
        using var output = new MemoryStream();
        document.Save(output);
        output.Position = 0;
        using var saved = DocumentFormat.OpenXml.Packaging.SpreadsheetDocument.Open(output, false);
        return string.Concat(saved.WorkbookPart!.WorksheetParts.Select(part => part.Worksheet!.OuterXml)).Replace(TreeOnlyRow, string.Empty);
    }

    private static object Converted(ExcelDocument document, ExcelFileFormat format) {
        using var output = new MemoryStream();
        document.Save(output, new ExcelSaveOptions { Format = format, LossPolicy = OfficeLossPolicy.Report });
        output.Position = 0;
        using ExcelDocument converted = ExcelDocument.Load(output);
        return Dump(converted);
    }

    private static string Text(object? value) => value switch {
        null => "null",
        string text => text,
        System.Collections.IEnumerable items => string.Join("\n", items.Cast<object?>().Select(Text)),
        IFormattable formattable => formattable.ToString(null, CultureInfo.InvariantCulture),
        _ => value.ToString()!
    };
}
