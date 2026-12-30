using OfficeIMO.Excel;
using OfficeIMO.Excel.Xlsb.Biff12;
using Xunit;

namespace OfficeIMO.Tests;

/// <summary>Formulas of rules count from the top left corner of the rectangle around all areas. The results come from Excel.</summary>
public sealed class ExcelRuleOriginTests {
    [Theory]
    [InlineData("C4 B2", "E8 G12", "C4")]
    [InlineData("B2 C4", "G12", "C4")]
    [InlineData("C2 B4", "E12 G10", "C2")]
    [InlineData("B4 C2", "G8 F12", "B4")]
    public void Rules_on_several_areas_act_on_the_same_cells_as_in_Excel(string areas, string ones, string match) {
        using ExcelDocument source = ExcelDocument.Create();
        ExcelSheet data = source.AddSheet("Data");
        foreach ((int row, int column) in ones.Split(' ').Select(static cell => ExcelA1.ParseCellRef(cell))) data.Cell(row, column).Value(1);
        data.Range(areas).Validation().CustomFormula("F10=1");
        data.Range(areas).ConditionalFormat().Formula("F10=1", OfficeColor.Red);
        foreach (string text in new[] { "Data!F10=1", "SUM(Data!F10:G11)=1" }) {
            data.CreateDataValidationCustomFormula(areas, text);
            data.AddConditionalFormattingRule(new ExcelConditionalFormat {
                Source = ExcelConditionalFormattingSource.Office2010Extension, Range = areas, Type = ExcelConditionalFormatType.Expression,
                Formulas = new[] { text }, DifferentialFillColor = OfficeColor.Red,
            });
        }

        byte[] xlsb = source.ToBytes(ExcelFileFormat.Xlsb);
        foreach (ExcelDocument document in new[] { source, Load(source.ToBytes(ExcelFileFormat.Xlsx)), Load(xlsb) }) {
            ExcelSheet sheet = document["Data"];
            string[] expected = { "Data!F10=1", "F10=1", "SUM(Data!F10:G11)=1" };
            Assert.Equal(expected, sheet.GetDataValidations().Select(static rule => rule.Formula1!.Replace("'", "")).OrderBy(static text => text, StringComparer.Ordinal));
            Assert.Equal(expected, sheet.GetConditionalFormattingRules().Select(static rule => rule.Formulas.Single().Replace("'", "")).OrderBy(static text => text, StringComparer.Ordinal));
            sheet.RemoveConditionalFormattingRule(sheet.GetConditionalFormattingRules().Single(static rule => rule.Formulas.Single().StartsWith("SUM", StringComparison.Ordinal)));
            Assert.Equal(new[] { match }, FilledCells(sheet, areas));
            if (document != source) document.Dispose();
        }

        // Eight rows down and four columns right of B2, whichever area comes first. References with a sheet name have offsets too.
        XlsbRecord[] records = XlsbRecordReader.ReadAll(new MemoryStream(PackageEntries.ReadBytes(xlsb, "xl/worksheets/sheet1.bin"))).ToArray();
        byte[] cellOffset = { 8, 0, 0, 0, 4, 0xC0 };
        byte[] areaOffset = { 8, 0, 0, 0, 9, 0, 0, 0, 4, 0xC0, 5, 0xC0 };
        foreach ((int type, int count, byte[] tokens) in new[] { (64, 1, cellOffset), (463, 1, cellOffset), (1053, 1, cellOffset), (1053, 1, areaOffset), (1048, 1, cellOffset), (1048, 1, areaOffset) }) {
            Assert.Equal(count, records.Count(record => record.Type == type && Contains(record.Data, tokens)));
        }
    }

    [Theory]
    [InlineData("C4 B2")]
    [InlineData("B4 C2")]
    [InlineData("C4:D8")]
    public void XLS_keeps_rules_on_several_areas(string areas) {
        using ExcelDocument source = ExcelDocument.Create();
        ExcelSheet data = source.AddSheet("Data");
        data.Range(areas).Validation().CustomFormula("F10=1");
        data.Range(areas).ConditionalFormat().Formula("F10=1", OfficeColor.Red);
        using ExcelDocument xls = Load(source.ToBytes(ExcelFileFormat.Xls));
        Assert.Equal(areas + "|F10=1", xls["Data"].GetDataValidations().Select(static rule => rule.Range + "|" + rule.Formula1).Single());
        Assert.Equal(areas + "|F10=1", xls["Data"].GetConditionalFormattingRules().Select(static rule => rule.Range + "|" + rule.Formulas.Single()).Single());
    }

    [Fact]
    public void Rules_that_Excel_saved_as_XLSB_are_read_and_written_with_the_same_offsets() {
        string path = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Documents", "ExcelRuleCorpus", "rule-origin-native.xlsb");
        byte[] saved = File.ReadAllBytes(path);
        using ExcelDocument native = Load(saved);
        foreach (ExcelSheet sheet in native.Sheets) {
            string source = sheet.Name.Replace(" 2010", string.Empty);
            string formula = (source == sheet.Name ? string.Empty : "'" + source + "'!") + (source == "E6 to F8" ? "A2=1" : "F10=1");
            Assert.Equal(formula, sheet.GetDataValidations().Single().Formula1);
            Assert.Equal(formula, sheet.GetConditionalFormattingRules().Single().Formulas.Single());
        }
        // Excel keeps the orange fill of a 2010 rule beside it.
        Assert.Matches("<dxf>.*FFFFC000.*</dxf>", PackageEntries.ReadText(native.ToBytes(ExcelFileFormat.Xlsx), "xl/worksheets/sheet2.xml"));

        // Written from XLSX, so no native record is kept. The last two sheets refer to cells above and to the left.
        using ExcelDocument converted = Load(native.ToBytes(ExcelFileFormat.Xlsx));
        byte[] written = converted.ToBytes(ExcelFileFormat.Xlsb);
        byte[] up = { 0xFC, 0xFF, 0x0F, 0x00, 0xFC, 0xFF };
        foreach (string part in new[] { "xl/worksheets/sheet11.bin", "xl/worksheets/sheet12.bin" }) {
            Assert.Equal(2, CountRecords(saved));
            Assert.Equal(2, CountRecords(written));
            int CountRecords(byte[] workbook) => XlsbRecordReader.ReadAll(new MemoryStream(PackageEntries.ReadBytes(workbook, part))).Count(record => Contains(record.Data, up));
        }
    }

    [Theory]
    [InlineData("none", "B4 C2|F8=1", "B4")]
    [InlineData("delete row 2", "B3|F9=1", "B3")]
    [InlineData("delete column B", "B2|F8=1", "B2")]
    [InlineData("insert row 1", "B5 C3|F9=1", "B5")]
    [InlineData("insert column 1", "C4 D2|G8=1", "C4")]
    [InlineData("shift down", "B5 C2|F7=1", "B5")]
    [InlineData("move both", "I14 J12|M18=1", "I14")]
    [InlineData("clear C2", "B4|F10=1", "B4")]
    public void Edits_keep_the_references_of_a_rule_that_Excel_saved(string edit, string expected, string match) {
        using ExcelDocument document = ExcelDocument.Load(Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Documents", "ExcelRuleCorpus", "rule-origin-native.xlsx"));
        ExcelSheet sheet = document["Trial"];
        // The rule on B4 reads F10, so a value there shows whether it still does.
        sheet.Cell(10, 6).Value(1);
        switch (edit) {
            case "delete row 2": sheet.DeleteRows(2); break;
            case "delete column B": sheet.DeleteColumns(2); break;
            case "insert row 1": sheet.InsertRows(1); break;
            case "insert column 1": sheet.InsertColumns(1); break;
            case "shift down": sheet.InsertCells("B3", ExcelCellShiftDirection.Down); break;
            case "move both": sheet.PlanMoveRange("B2:G12", "I12").Apply(); break;
            case "clear C2": sheet.RemoveDataValidations("C2"); sheet.ClearConditionalFormatting("C2"); break;
        }

        Assert.Equal(expected, sheet.GetDataValidations().Select(static rule => rule.Range + "|" + rule.Formula1).Single());
        Assert.Equal(expected, sheet.GetConditionalFormattingRules().Select(static rule => rule.Range + "|" + rule.Formulas.Single()).Single());
        Assert.Contains(match, FilledCells(sheet, expected.Split('|')[0]));
    }

    [Fact]
    public void Rules_created_or_sorted_on_several_areas_read_their_own_cells() {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Data");
        sheet.Range("C4 B6").ConditionalFormat().Text(ExcelConditionalFormatType.ContainsText, "x");
        Assert.Equal("NOT(ISERROR(SEARCH(\"x\",B4)))", sheet.GetConditionalFormattingRules().Single().Formulas.Single());

        for (int row = 1; row <= 3; row++) sheet.Cell(row, 10).Value(4 - row);
        sheet.CreateDataValidationCustomFormula("J1", "K1>0");
        sheet.SortRangeByColumn("J1:J3", 1, hasHeaderRow: false);
        Assert.Equal("J3|K3>0", sheet.GetDataValidations().Select(static rule => rule.Range + "|" + rule.Formula1).Single());
    }

    [Fact]
    public void Edits_are_checked_with_the_references_that_they_move() {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Data");
        // Without B2 the rule starts at B3 and reads A2:B2, of which only B2 is deleted.
        sheet.CreateDataValidationCustomFormula("B2:C3", "SUM(A1:B1)>0");
        Assert.Throws<InvalidOperationException>(() => sheet.DeleteCells("B2:C2", ExcelCellShiftDirection.Up));
        Assert.Equal("B2:C3|SUM(A1:B1)>0", sheet.GetDataValidations().Select(static rule => rule.Range + "|" + rule.Formula1).Single());

        // The rule counts from D10, where none of its areas is. F10 reads B10, which seen from D10 is at the other end of the sheet.
        ExcelSheet other = document.AddSheet("Other");
        other.CreateDataValidationCustomFormula("F10 D12", "XFD10=1");
        other.InsertColumns(1);
        Assert.Equal("G10 E12|A10=1", other.GetDataValidations().Select(static rule => rule.Range + "|" + rule.Formula1).Single());
    }

    [Fact]
    public void A_move_over_the_first_cell_of_a_rule_is_checked_with_the_cell_that_stays() {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Data");
        // K10 stays and reads B10:C10, of which only B10 is moved.
        sheet.CreateDataValidationCustomFormula("J1 K10", "SUM(A1:B1)>0");
        Assert.Throws<InvalidOperationException>(() => sheet.PlanMoveRange("B10:B11", "J1").Apply());
        Assert.Equal("J1 K10|SUM(A1:B1)>0", sheet.GetDataValidations().Select(static rule => rule.Range + "|" + rule.Formula1).Single());
    }

    [Theory]
    [InlineData("delete column D", "Data!C2>0")]
    [InlineData("insert column E", "Data!E2>0")]
    [InlineData("delete row 3", "Data!D1>0")]
    [InlineData("insert row 4", "Data!D3>0")]
    [InlineData("delete D4", "Data!C2>0")]
    public void Edits_keep_the_references_of_rules_on_other_sheets(string edit, string expected) {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet data = document.AddSheet("Data");
        ExcelSheet rules = document.AddSheet("Rules");
        // The formula counts from B2, so C4 reads Data!E4.
        rules.CreateDataValidationCustomFormula("C4 B6 D2", "Data!D2>0");
        switch (edit) {
            case "delete column D": data.DeleteColumns(4); break;
            case "insert column E": data.InsertColumns(5); break;
            case "delete row 3": data.DeleteRows(3); break;
            case "insert row 4": data.InsertRows(4); break;
            case "delete D4": data.DeleteCells("D4", ExcelCellShiftDirection.Left); break;
        }

        Assert.Equal("C4 B6 D2|" + expected, rules.GetDataValidations().Select(static rule => rule.Range + "|" + rule.Formula1!.Replace("'", "")).Single());
    }

    [Fact]
    public void A_rule_on_another_sheet_stays_when_a_repetition_is_refused() {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet data = document.AddSheet("Data");
        ExcelSheet rules = document.AddSheet("Rules");
        data.Cell(2, 1).Value("{{Value}}");
        data.Cell(3, 1).Value("fixed");
        // B4 reads Data!A3, whose copies are not next to each other.
        rules.CreateDataValidationCustomFormula("B4 C2", "SUMPRODUCT(Data!A1)>0");
        var items = new[] { new Dictionary<string, object?> { ["Value"] = 1 }, new Dictionary<string, object?> { ["Value"] = 2 } };
        Assert.ThrowsAny<Exception>(() => data.ApplyTemplateRows(2, items, new ExcelTemplateOptions { RowsPerItem = 2 }));
        Assert.Equal("SUMPRODUCT(Data!A1)>0", rules.GetDataValidations().Single().Formula1);
    }

    [Fact]
    public void A_rule_that_an_edit_on_another_sheet_leaves_alone_keeps_its_text() {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet data = document.AddSheet("Data");
        ExcelSheet rules = document.AddSheet("Rules");
        // One row further down, the cell LOG9 has the name of a function.
        const string formula = "AND(LOG9 (LOG9)>0,Data!A1>0)";
        rules.CreateDataValidationCustomFormula("B3 C2", formula);
        data.DeleteColumns(5);
        data.DeleteRows(20);
        data.Cell(10, 1).Value("{{Value}}");
        data.ApplyTemplateRows(10, new[] { 1, 2 }.Select(static value => new Dictionary<string, object?> { ["Value"] = value }));
        Assert.Equal(formula, rules.GetDataValidations().Single().Formula1);
    }

    [Fact]
    public void A_long_rule_formula_survives_edits_on_another_sheet() {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet data = document.AddSheet("Data");
        ExcelSheet rules = document.AddSheet("Rules");
        // For XFD1 the formula is longer than a formula may be.
        string formula = "Data!$A$1+" + string.Join("+", Enumerable.Repeat("A1", 1700)) + ">0";
        rules.Range("XFD1 A2").ConditionalFormat().Formula(formula, OfficeColor.Red);
        data.DeleteColumns(2);
        Assert.Equal(formula, rules.GetConditionalFormattingRules().Single().Formulas.Single());
    }

    [Theory]
    // One rule still says it all: B2 to B10 compare their own cell.
    [InlineData("B2:B10", "B2>5", "B2:B5", "B6:B10 D2:D5|B2>5")]
    // The moved cells still read A2 to A5, which stay where they are.
    [InlineData("B2:B10", "A2>5", "B2:B5", "B6:B10|A6>5", "D2:D5|A2>5")]
    [InlineData("B8 B2", "A2>5", "B2", "B8|A8>5", "D2|A2>5")]
    // Every cell keeps the neighbour that it compares with: B6 now finds it in D5, and the moved D3 to D5 in the cell above.
    [InlineData("B2:B10", "B2>B1", "B2:B5", "B7:B10 D3:D5|B3>B2", "B6|B6>D5", "D2|D2>B1")]
    public void Moving_some_cells_of_a_rule_keeps_it_on_both_parts(string areas, string formula, string moved, string kept, params string?[] separate) {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Data");
        var scale = new ExcelConditionalFormat {
            Range = areas, Type = ExcelConditionalFormatType.ColorScale, ColorScaleColors = new OfficeColor?[] { OfficeColor.Red, OfficeColor.Lime },
            ColorScaleThresholds = new[] {
                new ExcelConditionalFormatThreshold { Type = ExcelConditionalFormatThresholdType.Formula, Value = "A1" }, new ExcelConditionalFormatThreshold { Type = ExcelConditionalFormatThresholdType.Maximum },
            },
        };
        foreach (string text in new[] { formula, "Data!" + formula }) sheet.CreateDataValidationCustomFormula(areas, text);
        foreach (ExcelConditionalFormattingSource source in new[] { ExcelConditionalFormattingSource.Standard, ExcelConditionalFormattingSource.Office2010Extension }) {
            sheet.AddConditionalFormattingRule(new ExcelConditionalFormat {
                Source = source, Range = areas, Type = ExcelConditionalFormatType.Expression, Formulas = new[] { formula }, DifferentialFillColor = OfficeColor.Red,
            });
        }
        sheet.AddConditionalFormattingRule(scale);

        sheet.PlanMoveRange(moved, "D2").Apply();
        using ExcelDocument saved = Load(document.ToBytes(ExcelFileFormat.Xlsx));
        string[] expected = new[] { kept }.Concat(separate.Where(static item => item != null).Select(static item => item!)).OrderBy(static item => item, StringComparer.Ordinal).ToArray();
        ExcelSheet result = saved["Data"];
        Assert.Equal(expected, result.GetDataValidations().Where(static rule => rule.Formula1!.IndexOf('!') < 0).Select(static rule => rule.Range + "|" + rule.Formula1).OrderBy(static item => item, StringComparer.Ordinal));
        Assert.Equal(expected, result.GetDataValidations().Where(static rule => rule.Formula1!.IndexOf('!') >= 0).Select(static rule => rule.Range + "|" + rule.Formula1!.Replace("Data!", string.Empty)).OrderBy(static item => item, StringComparer.Ordinal));
        ExcelConditionalFormat[] formats = result.GetConditionalFormattingRules().ToArray();
        foreach (ExcelConditionalFormattingSource source in new[] { ExcelConditionalFormattingSource.Standard, ExcelConditionalFormattingSource.Office2010Extension }) {
            Assert.Equal(expected, formats.Where(rule => rule.Source == source && rule.Type == ExcelConditionalFormatType.Expression).Select(static rule => rule.Range + "|" + rule.Formulas.Single()).OrderBy(static item => item, StringComparer.Ordinal));
        }
        // A color scale compares all its cells, so it stays one rule.
        Assert.Equal(areas == "B8 B2" ? "B8 D2" : "B6:B10 D2:D5", Assert.Single(formats, static rule => rule.Type == ExcelConditionalFormatType.ColorScale).Range);
        Assert.Equal(formats.Length, formats.Select(static rule => rule.Priority).Distinct().Count());
    }

    private static string[] FilledCells(ExcelSheet sheet, string areas) {
        (int Row, int Column)[] cells = areas.Split(' ').Select(static area => ExcelA1.ParseCellRef(area)).Select(static cell => (cell.Row, cell.Col)).ToArray();
        return cells.Where(cell => {
            string address = ExcelA1.CellReference(cell.Row, cell.Column);
            return ExcelConditionalVisualEvaluator.EvaluateFormats(sheet, new ExcelConditionalCells(new[] { cell.Row }, new[] { cell.Column }, static _ => string.Empty),
                address, new DateTime(2026, 1, 1), new List<OfficeDiagnostic>())?[0]?.FillColorArgb != null;
        }).Select(static cell => ExcelA1.CellReference(cell.Row, cell.Column)).ToArray();
    }

    private static bool Contains(byte[] data, byte[] tokens) =>
        Enumerable.Range(0, Math.Max(0, data.Length - tokens.Length + 1)).Any(start => data.Skip(start).Take(tokens.Length).SequenceEqual(tokens));

    private static ExcelDocument Load(byte[] bytes) => ExcelDocument.Load(new MemoryStream(bytes));
}
