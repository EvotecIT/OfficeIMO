using System.IO.Compression;
using System.Xml.Linq;
using OfficeIMO.Excel;
using OfficeIMO.Excel.Xlsb.Biff12;
using Xunit;

namespace OfficeIMO.Tests;

/// <summary>Sparklines and Excel 2010 conditional formatting in XLSB files.</summary>
public sealed class ExcelXlsbWorksheetExtensionTests {
    private static readonly XNamespace Main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";

    private const string Bar = "{11111111-2222-4333-8444-555555555555}";

    private const string DataBar = "<conditionalFormatting sqref='A1:A5'><cfRule type='dataBar' priority='1'><dataBar><cfvo type='min'/><cfvo type='max'/><color rgb='FF638EC6'/></dataBar>"
        + "<extLst><ext uri='{B025F937-C7B1-47D3-B67F-A62EFF666E3E}'><x14:id>" + Bar + "</x14:id></ext></extLst></cfRule></conditionalFormatting>";

    private const string Rules = "<ext uri='{78C0D931-6437-407D-A8EE-F0AAD7539E65}'><x14:conditionalFormattings>"
        + "<x14:conditionalFormatting><x14:cfRule type='dataBar' id='" + Bar + "'><x14:dataBar minLength='0' maxLength='100' border='1' direction='rightToLeft' negativeBarBorderColorSameAsPositive='0' axisPosition='middle'>"
        + "<x14:cfvo type='autoMin'/><x14:cfvo type='autoMax'/><x14:borderColor rgb='FF638EC6'/><x14:negativeFillColor rgb='FFFF0000'/><x14:negativeBorderColor theme='5'/><x14:axisColor rgb='FF000000'/></x14:dataBar></x14:cfRule><xm:sqref>A1:A5</xm:sqref></x14:conditionalFormatting>"
        + "<x14:conditionalFormatting><x14:cfRule type='cellIs' priority='2' stopIfTrue='1' operator='between' id='{AAAAAAAA-0000-4000-8000-000000000001}'><xm:f>Limits!$A$1</xm:f><xm:f>B2+Limits!$A$2</xm:f>"
        + "<x14:dxf><font><b/><color rgb='FF9C0006'/></font><fill><patternFill><bgColor rgb='FFFFC7CE'/></patternFill></fill></x14:dxf></x14:cfRule><xm:sqref>B2:B5 D2</xm:sqref></x14:conditionalFormatting>"
        + "<x14:conditionalFormatting><x14:cfRule type='iconSet' priority='3' id='{AAAAAAAA-0000-4000-8000-000000000002}'><x14:iconSet iconSet='3Stars' showValue='0' custom='1'><x14:cfvo type='percent'><xm:f>0</xm:f></x14:cfvo><x14:cfvo type='num' gte='0'><xm:f>2.5</xm:f></x14:cfvo>"
        + "<x14:cfvo type='formula'><xm:f>Limits!$A$2</xm:f></x14:cfvo><x14:cfIcon iconSet='NoIcons' iconId='0'/><x14:cfIcon iconSet='3Triangles' iconId='1'/><x14:cfIcon iconSet='5Boxes' iconId='4'/></x14:iconSet></x14:cfRule>"
        + "<x14:cfRule type='colorScale' priority='4' id='{AAAAAAAA-0000-4000-8000-000000000003}'><x14:colorScale><x14:cfvo type='min'/><x14:cfvo type='max'/><x14:color rgb='FFF8696B'/><x14:color theme='4'/></x14:colorScale></x14:cfRule><xm:sqref>C1:C5</xm:sqref></x14:conditionalFormatting>"
        + "</x14:conditionalFormattings></ext>";

    private const string Sparklines = "<ext uri='{05C60535-1F16-4fd2-B633-F4F36F0B64E0}'><x14:sparklineGroups>"
        + "<x14:sparklineGroup manualMax='7.5' manualMin='-1' lineWeight='2.25' dateAxis='1' displayEmptyCellsAs='span' markers='1' high='1' last='1' displayXAxis='1' displayHidden='1' minAxisType='custom' maxAxisType='custom' rightToLeft='1'>"
        + Colors + "<xm:f>Limits!A1:C1</xm:f><x14:sparklines><x14:sparkline><xm:f>Data!A1:C1</xm:f><xm:sqref>F1</xm:sqref></x14:sparkline><x14:sparkline><xm:sqref>F2</xm:sqref></x14:sparkline></x14:sparklines></x14:sparklineGroup>"
        + "<x14:sparklineGroup type='stacked' displayEmptyCellsAs='gap' low='1' first='1' negative='1' minAxisType='group'>" + Colors
        + "<x14:sparklines><x14:sparkline><xm:f>Limits!A1:A2</xm:f><xm:sqref>G1</xm:sqref></x14:sparkline></x14:sparklines></x14:sparklineGroup></x14:sparklineGroups></ext>";

    private const string Colors = "<x14:colorSeries rgb='FF376092'/><x14:colorNegative rgb='FFD00000'/><x14:colorAxis rgb='FF000000'/><x14:colorMarkers theme='4'/>"
        + "<x14:colorFirst rgb='FFD00001'/><x14:colorLast rgb='FFD00002'/><x14:colorHigh rgb='FFD00003'/><x14:colorLow indexed='12'/>";

    [Fact]
    public void Sparklines_and_Excel_2010_rules_survive_xlsb() {
        byte[] package = CreateWorkbook(Rules + Sparklines);
        using ExcelDocument source = Load(package);
        using ExcelDocument loaded = Load(source.ToBytes(ExcelFileFormat.Xlsb));
        AssertSame(Describe(package), loaded);
        using ExcelDocument spelled = Load(CreateWorkbook(Rules.Replace("showValue='0'", "showValue='false'") + Sparklines));
        using ExcelDocument read = Load(spelled.ToBytes(ExcelFileFormat.Xlsb));
        AssertSame(Describe(package), read);

        // Written by Excel.
        byte[] sample = File.ReadAllBytes(Path.Combine(RepositoryTestPaths.Find(), "Sources", "OfficeIMO.TestAssets", "Documents", "SampleFileExcel.xlsx"));
        using ExcelDocument original = Load(sample);
        using ExcelDocument converted = Load(original.ToBytes(ExcelFileFormat.Xlsb, new ExcelSaveOptions { LossPolicy = OfficeLossPolicy.Report }));
        Assert.Contains(Describe(sample), static line => line.Contains("x14:cfRule") || line.Contains("cfvo"));
        AssertSame(Describe(sample), converted);
    }

    [Theory]
    [InlineData(Rules)]
    [InlineData(Sparklines)]
    [InlineData(Validations)]
    public void Print_options_separate_extensions_from_conditional_formats(string extensions) {
        // Excel can't open a worksheet in which an extension follows an ordinary conditional format directly.
        const int brtHLink = 494, brtMargins = 476, brtPrintOptions = 477;
        using ExcelDocument source = Load(CreateWorkbook(extensions));
        byte[] created = source.ToBytes(ExcelFileFormat.Xlsb);
        AssertSeparated(created, brtPrintOptions);

        // A hyperlink takes the place of the print options, and is gone again after an edit.
        source["Data"].AddHyperlink("J9", source["Limits"], "A1");
        byte[] linked = source.ToBytes(ExcelFileFormat.Xlsb);
        AssertSeparated(linked, brtHLink);
        using (ExcelDocument edited = Load(linked)) {
            edited["Data"].RemoveHyperlink("J9");
            AssertSeparated(edited.ToBytes(ExcelFileFormat.Xlsb), brtPrintOptions);
        }

        // A file saved without a separator gets one, with and without an edit.
        IReadOnlyList<XlsbRecord> records = ReadRecords(created);
        using var part = new MemoryStream();
        foreach (XlsbRecord record in records.Where(static record => record.Type != brtPrintOptions)) XlsbRecordWriter.Write(part, record.Type, record.Data);
        byte[] adjacent = PackageEntries.Replace(created, "xl/worksheets/sheet1.bin", part.ToArray());
        foreach (Action<ExcelDocument> edit in new Action<ExcelDocument>[] {
            static _ => { },
            static workbook => workbook["Limits"].Cell(1, 1).Value(7),
            static workbook => workbook["Data"].Cell(1, 1).Value(7),
            static workbook => workbook["Data"].AddSparklines("A2:C2", "H1")
        }) {
            using ExcelDocument repaired = Load(adjacent);
            edit(repaired);
            byte[] saved = repaired.ToBytes(ExcelFileFormat.Xlsb);
            AssertSeparated(saved, brtPrintOptions);
            using ExcelDocument unchanged = Load(saved);
            Assert.Equal(saved, unchanged.ToBytes(ExcelFileFormat.Xlsb));
        }

        static void AssertSeparated(byte[] xlsb, int separator) {
            const int brtEndConditionalFormatting = 462;
            int[] types = ReadRecords(xlsb).Select(static record => record.Type).ToArray();
            Assert.Equal(separator, types[Array.LastIndexOf(types, brtEndConditionalFormatting) + 1]);
            Assert.Equal(separator == brtPrintOptions ? 1 : 0, types.Count(static type => type == brtPrintOptions));
            Assert.DoesNotContain(brtMargins, types);
        }
    }

    private const string Validations = "<ext uri='{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}'><x14:dataValidations disablePrompts='1' xWindow='40' yWindow='60' count='5'>"
        + "<x14:dataValidation type='list' allowBlank='1' showInputMessage='1' showErrorMessage='1' promptTitle='Pick' prompt='One_x000A_of these'><x14:formula1><xm:f>Limits!$A$1:$A$2</xm:f></x14:formula1><xm:sqref>F1:F5 H2</xm:sqref></x14:dataValidation>"
        + "<x14:dataValidation type='list' showDropDown='1'><x14:formula1><xm:f>Limits!$A$1</xm:f></x14:formula1><xm:sqref>G1</xm:sqref></x14:dataValidation>"
        + "<x14:dataValidation type='custom' errorStyle='warning' errorTitle='Limit' error='Too high'><x14:formula1><xm:f>B2+Limits!A1&lt;SUM(Limits!$A$1:$A$2)</xm:f></x14:formula1><xm:sqref>B2:C5</xm:sqref></x14:dataValidation>"
        + "<x14:dataValidation type='whole' errorStyle='information' imeMode='hiragana' operator='notBetween'><x14:formula1><xm:f>1</xm:f></x14:formula1><x14:formula2><xm:f>Limits!$A$2</xm:f></x14:formula2><xm:sqref>A1:A5</xm:sqref></x14:dataValidation>"
        + "<x14:dataValidation type='decimal' operator='greaterThan'><x14:formula1><xm:f>Limits!$A$1</xm:f></x14:formula1><xm:sqref>D1</xm:sqref></x14:dataValidation></x14:dataValidations></ext>";

    [Fact]
    public void Excel_2010_validations_survive_xlsb() {
        byte[] package = CreateWorkbook(Rules + Validations + Sparklines);
        using ExcelDocument source = Load(package);
        byte[] xlsb = source.ToBytes(ExcelFileFormat.Xlsb);
        Assert.Equal(5, ReadRecords(xlsb).Count(static record => record.Type == 1053));
        using ExcelDocument loaded = Load(xlsb);
        AssertSame(Describe(package), loaded);
    }

    [Fact]
    public void Excel_2010_validations_of_a_loaded_xlsb_follow_edits_of_the_workbook() {
        using ExcelDocument source = Load(CreateWorkbook(Rules + Validations));
        byte[] xlsb = source.ToBytes(ExcelFileFormat.Xlsb);

        // Rules that nobody touched keep their records, with the sheet they name at its new place.
        using (ExcelDocument untouched = Load(xlsb)) {
            untouched["Data"].Cell(1, 1).Value(7);
            byte[] kept = untouched.ToBytes(ExcelFileFormat.Xlsb);
            Assert.Equal(ReadRecords(xlsb).Where(static record => record.Type is 1053 or 1054).Select(static record => Convert.ToBase64String(record.Data)),
                ReadRecords(kept).Where(static record => record.Type is 1053 or 1054).Select(static record => Convert.ToBase64String(record.Data)));
        }

        using ExcelDocument document = Load(xlsb);
        document["Limits"].InsertRows(1, 2);
        document["Data"].InsertColumns(1, 1);
        document["Limits"].Name = "Upper limits";
        document["Data"].DeleteColumns(5, 1);
        document["Data"].UpdateDataValidations("G1", static rule => rule.Prompt = "Changed");
        using ExcelDocument reloaded = Load(document.ToBytes(ExcelFileFormat.Xlsb));
        string[] rules = reloaded["Data"].GetDataValidations().Select(static rule => $"{rule.Range}|{rule.Formula1}|{rule.Formula2}|{rule.Prompt}").ToArray();
        Assert.Equal(new[] {
            "F1:F5 H2|'Upper limits'!$A$3:$A$4||One\nof these", "G1|'Upper limits'!$A$3||Changed",
            "C2:D5|C2+'Upper limits'!A3<SUM('Upper limits'!$A$3:$A$4)||", "B1:B5|1|'Upper limits'!$A$4|"
        }, rules);
        Assert.Contains(reloaded["Data"].GetConditionalFormattingRules(), static rule => rule.Range == "C2:C5");
    }

    [Fact]
    public void A_typed_list_longer_than_a_text_constant_is_stored_like_Excel_stores_it() {
        byte[] sample = File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Documents", "XlsbCorpus", "excel-generated", "long-validation-list.xlsb"));
        string list = "\"" + string.Join(",", Enumerable.Range(1, 50).Select(static index => "Color" + index)) + "\"";
        using ExcelDocument excel = Load(sample);
        Assert.Equal(list, Assert.Single(excel["Data"].GetDataValidations()).Formula1);

        // SpreadsheetML allows such a list in an Excel 2010 rule only.
        byte[] xlsx = excel.ToBytes(ExcelFileFormat.Xlsx);
        Assert.Contains(Describe(xlsx), static line => line.Contains("extLst/ext/dataValidations/dataValidation/formula1/f \"Color1,"));
        using ExcelDocument converted = Load(xlsx);
        Assert.Equal(Assert.Single(ReadRecords(sample), static record => record.Type == 64).Data,
            Assert.Single(ReadRecords(converted.ToBytes(ExcelFileFormat.Xlsb)), static record => record.Type == 64).Data);
    }

    [Fact]
    public void List_sources_on_another_sheet_are_stored_like_Excel_stores_them() {
        // The records Excel wrote for the same two rules: a range, and a call that returns one. Only the index of the sheet in the
        // table of the file itself is ours: 2 behind PtgArea3d (3B) and PtgRef3d (3A), where Excel's file has 0.
        string[] expected = {
            "060000000100000002000000010000000100000004000000010000000100000001000000020000000F000000000000003B020000000000020000000000000003010C01FFFFFFFFFFFFFFFFFFFFFFFFFFFFFFFF",
            "060000000100000002000000010000000100000004000000030000000300000001000000020000001A00000000000000190100003A02000000000000001E00001E00001E030022044E0003010C01FFFFFFFFFFFFFFFFFFFFFFFFFFFFFFFF",
        };
        using ExcelDocument document = ExcelDocument.Create();
        document.AddSheet("Lists");
        ExcelSheet data = document.AddSheet("Data");
        data.Range("B2:B5").Validation().ListRange("Lists!$A$1:$A$3");
        data.Range("D2:D5").Validation().ListRange("OFFSET(Lists!$A$1,0,0,3)");
        data.UpdateDataValidations("B2:D5", static rule => rule.ShowInputMessage = rule.ShowErrorMessage = true);

        byte[] saved = document.ToBytes(ExcelFileFormat.Xlsb);
        Assert.Equal(expected, XlsbRecordReader.ReadAll(new MemoryStream(PackageEntries.ReadBytes(saved, "xl/worksheets/sheet2.bin")))
            .Where(static record => record.Type == 1053).Select(static record => BitConverter.ToString(record.Data).Replace("-", string.Empty)));
        using ExcelDocument loaded = Load(saved);
        Assert.Equal("OFFSET('Lists'!$A$1,0,0,3)", loaded["Data"].GetDataValidations("D2").Single().Formula1);
    }

    [Fact]
    public void A_long_list_that_Excel_saved_as_xlsx_is_a_plain_list() {
        // Excel turns the Excel 2010 rule into an ordinary one with the call that .xlsb files have.
        string[] items = Enumerable.Range(1, 50).Select(static index => "\"\"Color\"\"" + index).ToArray();
        string first = string.Join(",", items.Take(18)) + ",", second = string.Join(",", items.Skip(18)), list = "\"" + first + second + "\"";
        using ExcelDocument created = ExcelDocument.Create();
        created.AddSheet("Data").Range("B2:B5").Validation().List("Red", "Green");
        byte[] workbook = created.ToBytes(ExcelFileFormat.Xlsx);
        const string part = "xl/worksheets/sheet1.xml";
        string markup = System.Text.Encoding.UTF8.GetString(PackageEntries.ReadBytes(workbook, part));
        Assert.Contains("\"Red,Green\"", markup);
        workbook = PackageEntries.Replace(workbook, part, System.Text.Encoding.UTF8.GetBytes(
            markup.Replace("dataValidations ", "dataValidations disablePrompts=\"1\" ").Replace("\"Red,Green\"", "_xlfn._LONGTEXT(\"" + first + "\",\"" + second + "\")")));

        using ExcelDocument document = Load(workbook);
        ExcelSheet data = document["Data"];
        Assert.Equal(list, Assert.Single(data.GetDataValidations()).Formula1);
        byte[] xlsb = document.ToBytes(ExcelFileFormat.Xlsb);
        using ExcelDocument binary = Load(xlsb);
        Assert.Equal(list, Assert.Single(binary["Data"].GetDataValidations()).Formula1);

        // For choices with quotation marks, Excel puts a second copy of the list before the rule, with every choice quoted.
        const string quoted = "\"\"\"Color\"\"1\",\"\"\"Color\"\"2\"";
        using var sheet = new MemoryStream();
        foreach (XlsbRecord record in ReadRecords(xlsb)) {
            if (record.Type == 64) {
                XlsbRecordWriter.Write(sheet, 37, new byte[] { 1, 0, 0, 0, 0, 0 });
                XlsbRecordWriter.Write(sheet, 681, BitConverter.GetBytes(quoted.Length).Concat(System.Text.Encoding.Unicode.GetBytes(quoted)).ToArray());
                XlsbRecordWriter.Write(sheet, 38, Array.Empty<byte>());
            }
            XlsbRecordWriter.Write(sheet, record.Type, record.Data);
        }
        using ExcelDocument copied = Load(PackageEntries.Replace(xlsb, "xl/worksheets/sheet1.bin", sheet.ToArray()));
        Assert.Equal(list, Assert.Single(copied["Data"].GetDataValidations()).Formula1);
        Assert.Contains(Describe(copied.ToBytes(ExcelFileFormat.Xlsx)), static line => line.Contains("extLst/ext/dataValidations") && line.Contains(" disablePrompts=1"));
        // XLS cannot hold the prompt setting either, so the list is checked without it.
        using ExcelDocument plain = Load(PackageEntries.Replace(workbook, part, System.Text.Encoding.UTF8.GetBytes(
            System.Text.Encoding.UTF8.GetString(PackageEntries.ReadBytes(workbook, part)).Replace(" disablePrompts=\"1\"", string.Empty))));
        OfficeConversionException refusal = Assert.Throws<OfficeConversionException>(() => plain.ToBytes(ExcelFileFormat.Xls));
        Assert.Contains(refusal.Report.Diagnostics, static finding => finding.Message.Contains("data validation formulas outside the native XLS formula subset"));

        // SpreadsheetML allows such a list in an Excel 2010 rule only.
        data.UpdateDataValidations("B2", static rule => rule.Prompt = "Pick");
        data.UpdateDataValidations("B2", static rule => rule.Formula1 = rule.Formula1!.Replace("50", "51"));
        byte[] edited = document.ToBytes(ExcelFileFormat.Xlsx);
        Assert.Contains(Describe(edited), static line => line.Contains("extLst/ext/dataValidations ") && line.Contains(" disablePrompts=1"));
        Assert.Contains(Describe(edited), static line => line.Contains("extLst/ext/dataValidations/dataValidation/formula1/f \"\"\"Color"));
        Assert.DoesNotContain("LONGTEXT", System.Text.Encoding.UTF8.GetString(PackageEntries.ReadBytes(edited, part)));
        using ExcelDocument reloaded = Load(edited);
        Assert.Equal(list.Replace("50", "51"), Assert.Single(reloaded["Data"].GetDataValidations()).Formula1);
    }

    [Fact]
    public void Long_lists_of_a_loaded_xlsb_can_be_edited_next_to_other_rules() {
        // The first cut would fall into the surrogate pair, the second one between two escaped quotes.
        string list = "\"" + new string('a', 254) + "\U0001F600," + new string('b', 251) + "\"\"\"\",c\"";
        string rule = "<x14:dataValidation type='list'><x14:formula1><xm:f>" + list + "</xm:f></x14:formula1><xm:sqref>K1</xm:sqref></x14:dataValidation>";
        using ExcelDocument source = Load(CreateWorkbook(Validations.Replace("count='5'>", "count='6'>" + rule)));
        source["Data"].Range("L1").Validation().WholeNumber(ExcelDataValidationOperator.GreaterThan, 0);
        using ExcelDocument document = Load(source.ToBytes(ExcelFileFormat.Xlsb));
        Assert.Single(Describe(document.ToBytes(ExcelFileFormat.Xlsx)), static line => line.StartsWith("worksheet/extLst/ext/dataValidations ", StringComparison.Ordinal) && line.Contains(" count=6 disablePrompts=1"));

        document["Data"].InsertColumns(1, 1);
        document["Data"].UpdateDataValidations("L1", item => (item.Formula1, item.Prompt) = (" =" + list, "Pick"));
        // Joined texts are a formula, not one long list.
        Assert.Throws<ArgumentException>(() => document["Data"].UpdateDataValidations("L1", static item => item.Formula1 = "\"" + new string('b', 200) + "\"&\"" + new string('c', 80) + "\""));
        byte[] saved = document.ToBytes(ExcelFileFormat.Xlsb);
        Assert.Equal(2, ReadRecords(saved).Count(static record => record.Type == 64));
        using ExcelDocument reloaded = Load(saved);
        var read = Assert.Single(reloaded["Data"].GetDataValidations(), static item => item.Range == "L1");
        Assert.Equal((list, "Pick"), (read.Formula1, read.Prompt));
        Assert.Equal(7, reloaded["Data"].GetDataValidations().Count);
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void Cell_edits_that_would_break_the_ranges_of_an_Excel_2010_rule_change_nothing(bool validation) {
        string Rule(string range) => validation
            ? "<ext uri='{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}'><x14:dataValidations count='1'><x14:dataValidation type='custom'><x14:formula1><xm:f>TRUE</xm:f></x14:formula1><xm:sqref>" + range + "</xm:sqref></x14:dataValidation></x14:dataValidations></ext>"
            : "<ext uri='{78C0D931-6437-407D-A8EE-F0AAD7539E65}'><x14:conditionalFormattings><x14:conditionalFormatting><x14:cfRule type='expression' priority='9' id='{AAAAAAAA-0000-4000-8000-000000000009}'><xm:f>TRUE</xm:f></x14:cfRule><xm:sqref>" + range + "</xm:sqref></x14:conditionalFormatting></x14:conditionalFormattings></ext>";
        string[] Ranges(ExcelDocument document) => validation
            ? document["Data"].GetDataValidations().Select(static rule => rule.Range).ToArray()
            : document["Data"].GetConditionalFormattingRules().Select(static rule => rule.Range).Where(static range => range != "A1:A5").ToArray();

        using ExcelDocument partial = Load(CreateWorkbook(Rule("J2:K3")));
        Assert.Throws<InvalidOperationException>(() => partial["Data"].DeleteCells("J2:K2", ExcelCellShiftDirection.Left));
        Assert.Equal(new[] { "J2:K3" }, Ranges(partial));
        partial["Data"].DeleteCells("J2:J3", ExcelCellShiftDirection.Left);
        Assert.Equal(new[] { "J2:J3" }, Ranges(partial));

        using ExcelDocument last = Load(CreateWorkbook(Rule("XFD1")));
        last["Data"].Cell(9, 1).Value("stays");
        Assert.Throws<InvalidOperationException>(() => last["Data"].InsertColumns(1, 1));
        Assert.Equal("stays", last["Data"].Cell(9, 1).GetFormattedText());
        Assert.Equal(new[] { "XFD1" }, Ranges(last));
    }

    [Theory]
    [InlineData("delete column", "B2:B4", "AND(B2>$A$1,Limits!C2>0)", "B2")]
    [InlineData("shift left", "B2:B4", "AND(B2>$A$1,Limits!C2>0)", "B2")]
    [InlineData("delete row", "B2:C3", "AND(B2>$A$1,Limits!B3>0)", "B2")]
    [InlineData("shift up", "B2:C3", "AND(B2>$A$1,Limits!B3>0)", "B2")]
    [InlineData("move over", "B3:C4", "AND(B3>$A$1,Limits!B3>0)", "B3")]
    [InlineData("clear", "B3:C4", "AND(B3>$A$1,Limits!B3>0)", "B3")]
    public void Rule_formulas_count_from_the_first_cell_that_stays(string edit, string range, string formula, string threshold) {
        const string original = "AND(B2>$A$1,Limits!B2>0)";
        using ExcelDocument document = Load(CreateWorkbook(
            "<ext uri='{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}'><x14:dataValidations count='1'><x14:dataValidation type='custom'><x14:formula1><xm:f>"
            + original.Replace(">", "&gt;") + "</xm:f></x14:formula1><xm:sqref>B2:C4</xm:sqref></x14:dataValidation></x14:dataValidations></ext>"));
        ExcelSheet data = document["Data"];
        data.Range("B2:C4").Validation().CustomFormula("B2>$A$1");
        foreach (ExcelConditionalFormattingSource source in new[] { ExcelConditionalFormattingSource.Standard, ExcelConditionalFormattingSource.Office2010Extension }) {
            data.AddConditionalFormattingRule(new ExcelConditionalFormat {
                Source = source, Range = "B2:C4", Type = ExcelConditionalFormatType.Expression, Formulas = new[] { original }, DifferentialFillColor = OfficeColor.Lime,
            });
        }
        data.AddConditionalFormattingRule(new ExcelConditionalFormat {
            Range = "B2:C4", Type = ExcelConditionalFormatType.ColorScale, ColorScaleColors = new OfficeColor?[] { OfficeColor.Red, OfficeColor.Lime },
            ColorScaleThresholds = new[] {
                new ExcelConditionalFormatThreshold { Type = ExcelConditionalFormatThresholdType.Formula, Value = "B2" },
                new ExcelConditionalFormatThreshold { Type = ExcelConditionalFormatThresholdType.Maximum },
            },
        });

        switch (edit) {
            case "delete column": data.DeleteColumns(2); break;
            case "shift left": data.DeleteCells("B2:B4", ExcelCellShiftDirection.Left); break;
            case "delete row": data.DeleteRows(2); break;
            case "shift up": data.DeleteCells("B2:C2", ExcelCellShiftDirection.Up); break;
            case "move over": data.PlanMoveRange("E8:F8", "B2").Apply(); break;
            default: data.RemoveDataValidations("B2:C2"); data.ClearConditionalFormatting("B2:C2"); break;
        }

        ExcelConditionalFormat[] formats = data.GetConditionalFormattingRules().Where(static rule => !rule.Range.StartsWith("A", StringComparison.Ordinal)).ToArray();
        Assert.Equal(range + "|" + formula.Substring(4, 7), data.GetDataValidations().Where(static rule => !rule.Formula1!.StartsWith("AND", StringComparison.Ordinal)).Select(static rule => rule.Range + "|" + rule.Formula1).Single());
        Assert.Equal(Enumerable.Repeat(range + "|" + formula, 3),
            data.GetDataValidations().Where(static rule => rule.Formula1!.StartsWith("AND", StringComparison.Ordinal)).Select(static rule => rule.Range + "|" + rule.Formula1)
                .Concat(formats.Where(static rule => rule.Type == ExcelConditionalFormatType.Expression).Select(static rule => rule.Range + "|" + rule.Formulas.Single())));
        ExcelConditionalFormat scale = Assert.Single(formats, static rule => rule.Type == ExcelConditionalFormatType.ColorScale);
        Assert.Equal(range + "|" + threshold, scale.Range + "|" + scale.ColorScaleThresholds[0].Value);
    }

    [Fact]
    public void Rules_keep_their_references_when_other_cells_move() {
        using ExcelDocument document = Load(CreateWorkbook(string.Empty));
        ExcelSheet data = document["Data"];
        // The formula counts from B2, so D2 reads C2. Only D2 is left after the move.
        data.CreateDataValidationCustomFormula("C2 B4 D2", "A2>0");
        data.PlanMoveRange("C4:D7", "B2").Apply();
        Assert.Contains(data.GetDataValidations(), static rule => rule.Range == "D2" && rule.Formula1 == "C2>0");

        data.AddConditionalFormattingRule(new ExcelConditionalFormat {
            Range = "H2:H4", Type = ExcelConditionalFormatType.ColorScale, ColorScaleColors = new OfficeColor?[] { OfficeColor.Red, OfficeColor.Lime },
            ColorScaleThresholds = new[] {
                new ExcelConditionalFormatThreshold { Type = ExcelConditionalFormatThresholdType.Formula, Value = "Limits!$C$1" },
                new ExcelConditionalFormatThreshold { Type = ExcelConditionalFormatThresholdType.Maximum },
            },
        });
        document["Limits"].DeleteColumns(2);
        Assert.Equal("Limits!$B$1", data.GetConditionalFormattingRules().Single(static rule => rule.Range == "H2:H4").ColorScaleThresholds[0].Value);
    }

    [Fact]
    public void Ordinary_conditional_formats_that_refer_to_another_sheet_are_saved_as_excel_2010_rules() {
        using ExcelDocument source = ExcelDocument.Create();
        ExcelSheet data = source.AddSheet("Data");
        source.AddSheet("Limits").Cell(1, 1).Value(4);
        data.Range("A1:A9").ConditionalFormat().Formula("A1>5", OfficeColor.Blue);
        data.Range("C4 B2").ConditionalFormat().Formula("B2>Limits!A1", OfficeColor.Red);
        data.Range("D1:D9").ConditionalFormat().CellIs(ExcelConditionalFormattingOperator.Between, "Limits!$A$1", "9", OfficeColor.Lime);
        ExcelConditionalFormatThreshold limit = new() { Type = ExcelConditionalFormatThresholdType.Formula, Value = "Limits!$A$1" }, highest = new() { Type = ExcelConditionalFormatThresholdType.Maximum };
        foreach (ExcelConditionalFormattingSource kind in new[] { ExcelConditionalFormattingSource.Standard, ExcelConditionalFormattingSource.Office2010Extension }) {
            string column = kind == ExcelConditionalFormattingSource.Standard ? "E" : "G";
            var bar = new ExcelConditionalFormat { Range = column + "1:" + column + "9", Type = ExcelConditionalFormatType.DataBar, DataBarColor = OfficeColor.Blue, DataBarThresholds = new[] { limit, highest } };
            if (kind == ExcelConditionalFormattingSource.Standard) data.AddConditionalFormattingRule(bar);
            else data.AddConditionalDataBar(bar);
        }
        data.AddConditionalFormattingRule(new ExcelConditionalFormat { Range = "F1:F9", Type = ExcelConditionalFormatType.ColorScale,
            ColorScaleColors = new OfficeColor?[] { OfficeColor.Red, OfficeColor.Lime }, ColorScaleThresholds = new[] { limit, highest } });
        data.AddConditionalFormattingRule(new ExcelConditionalFormat { Range = "J1:J9", Type = ExcelConditionalFormatType.IconSet, IconSet = ExcelIconSet.ThreeArrows, IconSetReverse = true,
            IconSetThresholds = new[] { "0", "Limits!$A$1", "Limits!$A$1" }.Select(static value => new ExcelConditionalIconSetThreshold { Type = value == "0" ? ExcelConditionalFormatThresholdType.Percent : ExcelConditionalFormatThresholdType.Formula, Value = value }).ToArray() });
        data.AddConditionalFormattingRule(new ExcelConditionalFormat { Source = ExcelConditionalFormattingSource.Office2010Extension, Range = "I1:I9", Type = ExcelConditionalFormatType.Expression,
            Formulas = new[] { "I1>Limits!$A$1" }, DifferentialFillColor = OfficeColor.Orange });

        byte[] saved = source.ToBytes(ExcelFileFormat.Xlsb);
        using ExcelDocument loaded = Load(saved);
        AssertRules(loaded);
        using ExcelDocument numbered = Load(WithoutOwnFormats(saved));
        AssertRules(numbered);
        Assert.Equal(new[] { "A1:A9" }, loaded["Data"].GetConditionalFormattingRules().Where(static rule => rule.Source == ExcelConditionalFormattingSource.Standard).Select(static rule => rule.Range));

        // A rule added to a loaded XLSB takes the same way.
        loaded["Data"].Range("H1:H9").ConditionalFormat().Formula("H1<Limits!$A$1", OfficeColor.Red);
        saved = loaded.ToBytes(ExcelFileFormat.Xlsb);
        using ExcelDocument changed = Load(saved);
        AssertRules(changed, "H1:H9|H1<Limits!$A$1|FFFF0000");
        using ExcelDocument renumbered = Load(WithoutOwnFormats(saved));
        AssertRules(renumbered, "H1:H9|H1<Limits!$A$1|FFFF0000");

        // Excel finds the fill of a rule by its number in the ordinary formats, so that has to be right without the copy behind the rule.
        static byte[] WithoutOwnFormats(byte[] workbook) {
            using var sheet = new MemoryStream();
            int left = 0;
            foreach (XlsbRecord record in XlsbRecordReader.ReadAll(new MemoryStream(PackageEntries.ReadBytes(workbook, "xl/worksheets/sheet1.bin")))) {
                if (record.Type is >= 505 and <= 507) left++;
                else XlsbRecordWriter.Write(sheet, record.Type, record.Data);
            }
            Assert.True(left >= 9);
            return PackageEntries.Replace(workbook, "xl/worksheets/sheet1.bin", sheet.ToArray());
        }

        void AssertRules(ExcelDocument document, params string[] added) => Assert.Equal(
            data.GetConditionalFormattingRules().Where(static rule => rule.Source == ExcelConditionalFormattingSource.Standard || rule.Type == ExcelConditionalFormatType.Expression).OrderBy(static rule => rule.Priority).Select(Describe).Concat(added),
            document["Data"].GetConditionalFormattingRules().OrderBy(static rule => rule.Priority).Select(Describe));

        static string Describe(ExcelConditionalFormat rule) => rule.Range + "|" + string.Join(";", rule.Formulas.Concat(rule.DataBarThresholds.Concat(rule.ColorScaleThresholds).Select(static item => item.Value ?? item.Type.ToString())).Concat(rule.IconSetThresholds.Select(static item => item.Value!))).Replace("'", string.Empty)
            + "|" + rule.IconSet + (rule.IconSetReverse ? " reversed" : string.Empty) + (rule.DifferentialFillColor ?? rule.DataBarColor ?? rule.ColorScaleColors.FirstOrDefault())?.ToArgbHex();
    }

    [Fact]
    public void A_validation_that_cannot_be_read_leaves_the_others_and_the_sheet_usable() {
        // DVALS14 as MS-XLSB lays it out: BrtBeginDVals14 (FRTBlank, DVals), then rules of an FRTHeader, flags and four strings.
        byte[] none = { 0xFF, 0xFF, 0xFF, 0xFF, 0xFF, 0xFF, 0xFF, 0xFF, 0xFF, 0xFF, 0xFF, 0xFF, 0xFF, 0xFF, 0xFF, 0xFF };
        static byte[] Header(byte column, params byte[] formula) => new byte[] { 6, 0, 0, 0, 1, 0, 0, 0, 2, 0, 0, 0, 1, 0, 0, 0, 1, 0, 0, 0, 4, 0, 0, 0, column, 0, 0, 0, column, 0, 0, 0,
            1, 0, 0, 0, 2, 0, 0, 0, (byte)formula.Length, 0, 0, 0, 0, 0, 0, 0 }.Concat(formula).ToArray();
        // The same row and column as the validated cell, compared with 5.
        byte[] custom = Header(1, 0x4C, 0, 0, 0, 0, 0, 0xC0, 0x1E, 5, 0, 0x0D).Concat(new byte[] { 0x07, 0x01, 0, 0x01 }).Concat(none).ToArray();
        byte[] list = Header(2, 0x17, 1, 0, (byte)'x', 0).Concat(new byte[] { 0x83, 0, 0, 0x01 }).Concat(none).ToArray();
        byte[] unknown = Header(3, 0x1E, 5, 0).Concat(new byte[] { 0x0F, 0, 0, 0x01 }).Concat(none).ToArray();
        byte[] begin = new byte[22];
        begin[18] = 3;
        const string entries = "\"one,two,three\"";
        byte[] text = BitConverter.GetBytes(entries.Length).Concat(System.Text.Encoding.Unicode.GetBytes(entries)).ToArray();
        using ExcelDocument source = Load(CreateWorkbook(string.Empty));
        source.SetNamedRange("Local", "A1", source["Limits"], save: false);
        byte[] xlsb = InsertBeforeSheetEnd(source.ToBytes(ExcelFileFormat.Xlsb), (35, new byte[] { 2, 14, 0, 0 }), (1054, begin), (1053, custom),
            (37, new byte[] { 1, 0, 0, 0, 0, 0 }), (681, text), (38, Array.Empty<byte>()), (1053, list), (1053, unknown), (1154, Array.Empty<byte>()), (36, Array.Empty<byte>()));

        using ExcelDocument document = Load(xlsb);
        Assert.Equal(new[] { "B2:B5|B2>5", "C2:C5|" + entries }, document["Data"].GetDataValidations().Select(static rule => rule.Range + "|" + rule.Formula1));
        Assert.Contains(document.XlsbImportDiagnostics, static finding => finding.Code == "xlsb-data-validation-undecoded");

        // The sheet takes its name along, which renumbers the names in kept formulas; the list text is no formula.
        document["Data"].Cell(1, 1).Value(7);
        document.RemoveSheet("Limits");
        byte[] kept = document.ToBytes(ExcelFileFormat.Xlsb);
        Assert.Equal(new[] { custom, list, unknown }, ReadRecords(kept).Where(static record => record.Type == 1053).Select(static record => record.Data));
        Assert.Equal(text, Assert.Single(ReadRecords(kept), static record => record.Type == 681).Data);

        document["Data"].Range("H1").Validation().WholeNumber(ExcelDataValidationOperator.GreaterThan, 0);
        OfficeConversionException refusal = Assert.Throws<OfficeConversionException>(() => document.ToBytes(ExcelFileFormat.Xlsb));
        Assert.Contains(refusal.Report.Diagnostics, static finding => finding.Code == "xlsb-write-data-validation");
    }

    [Fact]
    public void Extensions_of_a_loaded_xlsb_can_be_changed_one_by_one() {
        using ExcelDocument source = Load(CreateWorkbook(Rules + Sparklines));
        using ExcelDocument document = Load(source.ToBytes(ExcelFileFormat.Xlsb));
        ExcelSheet data = document["Data"];
        OfficeColor color = OfficeColor.Lime;
        data.AddSparklines("A2:C2", "H1", type: ExcelSparklineType.Column, seriesColor: color, axisColor: color, negativeColor: color, markersColor: color,
            highColor: color, lowColor: color, firstColor: color, lastColor: color);
        using ExcelDocument added = Load(document.ToBytes(ExcelFileFormat.Xlsb));
        string[] expected = Describe(document.ToBytes(ExcelFileFormat.Xlsx));
        Assert.Contains(expected, static line => line.EndsWith("sqref H1", StringComparison.Ordinal));
        AssertSame(expected, added);

        // One rule goes, and one with a format that the file doesn't have yet comes.
        added["Data"].ClearConditionalFormatting("B2:D5");
        added["Data"].AddConditionalFormattingRule(new ExcelConditionalFormat {
            Source = ExcelConditionalFormattingSource.Office2010Extension, Range = "E1:E5", Type = ExcelConditionalFormatType.Expression, Priority = 9,
            Formulas = new[] { "Limits!$A$1>E1" }, DifferentialFillColor = OfficeColor.Lime, StopIfTrue = true,
        });
        using ExcelDocument changed = Load(added.ToBytes(ExcelFileFormat.Xlsb));
        expected = Describe(added.ToBytes(ExcelFileFormat.Xlsx));
        Assert.DoesNotContain(expected, static line => line.Contains("cellIs"));
        Assert.Contains(expected, static line => line.EndsWith("Limits!$A$1>E1", StringComparison.Ordinal));
        AssertSame(expected, changed);
    }

    [Theory]
    [InlineData("rule")]
    [InlineData("styles")]
    [InlineData("styles only")]
    [InlineData("styles of an ordinary rule")]
    public void A_rule_format_that_could_not_be_read_completely_is_not_written_again(string place) {
        using ExcelDocument source = Load(CreateWorkbook(string.Empty));
        ExcelConditionalFormat first = Rule("E1:E5", 8);
        if (place == "styles of an ordinary rule") {
            first.Source = ExcelConditionalFormattingSource.Standard;
            first.Formulas = new[] { "E1>1" };
        }
        source["Data"].AddConditionalFormattingRule(first);
        byte[] workbook = source.ToBytes(ExcelFileFormat.Xlsb);
        const string sheetPart = "xl/worksheets/sheet1.bin", stylesPart = "xl/styles.bin";
        if (place == "styles only") workbook = PackageEntries.Replace(workbook, sheetPart, Change(sheetPart, static record => record.Type is >= 505 and <= 507 ? null : record.Data));
        string changedPart = place == "rule" ? sheetPart : stylesPart;
        // One more property, of a type without a meaning. The count of properties follows the flags, and in a sheet also a header.
        int count = place == "rule" ? 8 : 4;
        workbook = PackageEntries.Replace(workbook, changedPart, Change(changedPart, record => {
            if (record.Type != 507) return record.Data;
            byte[] data = record.Data.Concat(new byte[] { 0x7F, 0, 4, 0 }).ToArray();
            data[count]++;
            return data;
        }));

        using ExcelDocument document = Load(workbook);
        // Writing the rules of the sheet again would lose the unread property.
        if (place == "styles of an ordinary rule") {
            ExcelConditionalFormat loaded = document["Data"].GetConditionalFormattingRules().Single(static rule => rule.Range == "E1:E5");
            loaded.Formulas = new[] { "Limits!$A$1>1" };
            document["Data"].UpdateConditionalFormattingRule(loaded);
        } else {
            document["Data"].AddConditionalFormattingRule(Rule("F1:F5", 9));
        }
        if (place == "styles") {
            // The rules know their own format, but in Excel they must not get the one with more in it.
            workbook = document.ToBytes(ExcelFileFormat.Xlsb);
            int differentialFormats = XlsbRecordReader.ReadAll(new MemoryStream(PackageEntries.ReadBytes(workbook, stylesPart))).Count(static record => record.Type == 507);
            Assert.Equal(2, differentialFormats);
            return;
        }
        OfficeConversionException refusal = Assert.Throws<OfficeConversionException>(() => document.ToBytes(ExcelFileFormat.Xlsb));
        Assert.Contains(refusal.Report.Diagnostics, static finding => finding.Code == "xlsb-write-conditional-formatting");

        byte[] Change(string part, Func<XlsbRecord, byte[]?> change) {
            using var changed = new MemoryStream();
            foreach (XlsbRecord record in XlsbRecordReader.ReadAll(new MemoryStream(PackageEntries.ReadBytes(workbook, part)))) {
                if (change(record) is { } data) XlsbRecordWriter.Write(changed, record.Type, data);
            }
            return changed.ToArray();
        }

        static ExcelConditionalFormat Rule(string range, int priority) => new() {
            Source = ExcelConditionalFormattingSource.Office2010Extension, Range = range, Type = ExcelConditionalFormatType.Expression, Priority = priority,
            Formulas = new[] { "Limits!$A$1>1" }, DifferentialFillColor = OfficeColor.Lime,
        };
    }

    [Fact]
    public void A_rule_that_looks_for_the_text_of_a_cell_becomes_a_formula_rule() {
        const string rule = "<ext uri='{78C0D931-6437-407D-A8EE-F0AAD7539E65}'><x14:conditionalFormattings><x14:conditionalFormatting><x14:cfRule type='containsText' priority='2' operator='containsText' id='{AAAAAAAA-0000-4000-8000-000000000001}'>"
            + "<xm:f>NOT(ISERROR(SEARCH($A$1,B1)))</xm:f><xm:f>$A$1</xm:f></x14:cfRule><xm:sqref>B1:B5</xm:sqref></x14:conditionalFormatting></x14:conditionalFormattings></ext>";
        using ExcelDocument document = Load(CreateWorkbook(rule));
        using ExcelDocument loaded = Load(document.ToBytes(ExcelFileFormat.Xlsb));
        ExcelConditionalFormat read = Assert.Single(loaded["Data"].GetConditionalFormattingRules(), static item => item.Priority == 2);
        Assert.Equal(ExcelConditionalFormatType.Expression, read.Type);
        Assert.Equal("NOT(ISERROR(SEARCH($A$1,B1)))", Assert.Single(read.Formulas));
    }

    [Fact]
    public void An_unknown_extension_is_reported_and_leaves_the_others_alone() {
        const string unknown = "<ext uri='{11111111-2222-3333-4444-555555555555}'><x14:unknown/></ext>";
        using ExcelDocument document = Load(CreateWorkbook(Rules + Sparklines + unknown));
        Assert.Throws<OfficeConversionException>(() => document.ToBytes(ExcelFileFormat.Xlsb));
        using ExcelDocument loaded = Load(document.ToBytes(ExcelFileFormat.Xlsb, new ExcelSaveOptions { LossPolicy = OfficeLossPolicy.Report }));
        AssertSame(Describe(CreateWorkbook(Rules + Sparklines)), loaded);
    }

    private static IReadOnlyList<XlsbRecord> ReadRecords(byte[] xlsb) =>
        XlsbRecordReader.ReadAll(new MemoryStream(PackageEntries.ReadBytes(xlsb, "xl/worksheets/sheet1.bin")));

    private static byte[] InsertBeforeSheetEnd(byte[] xlsb, params (int Type, byte[] Data)[] inserted) {
        const int brtEndSheet = 130;
        using var part = new MemoryStream();
        foreach (XlsbRecord record in ReadRecords(xlsb)) {
            if (record.Type == brtEndSheet) foreach ((int type, byte[] data) in inserted) XlsbRecordWriter.Write(part, type, data);
            XlsbRecordWriter.Write(part, record.Type, record.Data);
        }
        return PackageEntries.Replace(xlsb, "xl/worksheets/sheet1.bin", part.ToArray());
    }

    private static void AssertSame(string[] expected, ExcelDocument document) {
        string[] actual = Describe(document.ToBytes(ExcelFileFormat.Xlsx));
        Assert.True(expected.SequenceEqual(actual), string.Join(Environment.NewLine, expected.Except(actual).Select(static line => "- " + line).Concat(actual.Except(expected).Select(static line => "+ " + line))));
    }

    private static ExcelDocument Load(byte[] workbook) => ExcelDocument.Load(new MemoryStream(workbook));

    private static byte[] CreateWorkbook(string extensions) {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet data = document.AddSheet("Data");
        for (int row = 1; row <= 5; row++) for (int column = 1; column <= 3; column++) data.Cell(row, column).Value(row * column - 3);
        ExcelSheet limits = document.AddSheet("Limits");
        limits.Cell(1, 1).Value(1); limits.Cell(2, 1).Value(4);
        using var package = new MemoryStream();
        byte[] bytes = document.ToBytes(ExcelFileFormat.Xlsx);
        package.Write(bytes, 0, bytes.Length);
        using (var archive = new ZipArchive(package, ZipArchiveMode.Update, leaveOpen: true)) {
            ZipArchiveEntry entry = Worksheets(archive).First();
            string name = entry.FullName;
            XDocument markup = Read(entry);
            entry.Delete();
            XElement added = XElement.Parse($"<x xmlns='{Main}' xmlns:x14='http://schemas.microsoft.com/office/spreadsheetml/2009/9/main' xmlns:xm='http://schemas.microsoft.com/office/excel/2006/main'>{DataBar}<extLst>{extensions}</extLst></x>");
            markup.Root!.Element(Main + "sheetData")!.AddAfterSelf(added.Element(Main + "conditionalFormatting"));
            markup.Root.Add(added.Element(Main + "extLst"));
            using Stream output = archive.CreateEntry(name).Open();
            markup.Save(output);
        }
        return package.ToArray();
    }

    private static IEnumerable<ZipArchiveEntry> Worksheets(ZipArchive archive) =>
        archive.Entries.Where(static entry => entry.FullName.Contains("/worksheets/") && entry.FullName.EndsWith(".xml", StringComparison.Ordinal)).OrderBy(static entry => entry.FullName, StringComparer.Ordinal);

    private static XDocument Read(ZipArchiveEntry entry) {
        using Stream input = entry.Open();
        return XDocument.Load(input);
    }

    /// <summary>The conditional formatting and worksheet extensions, one line for each element.</summary>
    private static string[] Describe(byte[] xlsx) {
        using var package = new ZipArchive(new MemoryStream(xlsx));
        return Worksheets(package).SelectMany(static entry => Read(entry).Root!.Elements().Where(static item => item.Name.LocalName is "conditionalFormatting" or "extLst")
            .SelectMany(static item => item.DescendantsAndSelf()).Select(static node => string.Join("/", node.AncestorsAndSelf().Reverse().Select(static item => item.Name.LocalName))
                + string.Concat(node.Attributes().Where(static attribute => !attribute.IsNamespaceDeclaration && !attribute.Name.NamespaceName.Contains("/revision")).OrderBy(static attribute => attribute.Name.LocalName, StringComparer.Ordinal)
                    .Select(static attribute => " " + attribute.Name.LocalName + "=" + (attribute.Name.LocalName == "uri" ? attribute.Value.ToUpperInvariant() : attribute.Value))) + (node.HasElements ? string.Empty : " " + node.Value.Replace("'", string.Empty)))).ToArray();
    }
}
