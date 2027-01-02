using System.Text;
using OfficeIMO.Core.Internal;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests;

/// <summary>What Excel enforces in saved validation rules: the error alert, and the list sources it accepts.</summary>
public sealed class ExcelDataValidationAlertTests {
    private const string Refused = "INDEX(Lists!$A$1:$A$5,2):Lists!$A$4";

    [Theory]
    [InlineData(ExcelFileFormat.Xlsx)]
    [InlineData(ExcelFileFormat.Xlsb)]
    [InlineData(ExcelFileFormat.Xls)]
    public void New_rules_reject_other_values_until_the_alert_is_switched_off(ExcelFileFormat format) {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Data");
        sheet.Range("A1").Validation().List("Red", "Green");
        sheet.Range("B1").Validation().WholeNumber(ExcelDataValidationOperator.Between, 1, 10);
        sheet.Range("C1").Validation().List("Red", "Green");
        sheet.Range("D1").Validation().CustomFormula("LEN(D1)<5");
        sheet.Range("E1").Validation().List("Red", "Green");
        sheet.SetDataValidationMessages("B1", new ExcelDataValidationMessageOptions { Prompt = "1 to 10" });
        sheet.UpdateDataValidations("C1", static rule => rule.ShowErrorMessage = false);
        sheet.SetDataValidationMessages("D1", new ExcelDataValidationMessageOptions { PreserveShowMessageFlags = true });

        using ExcelDocument loaded = Load(document.ToBytes(format));
        // A prompt leaves the setting of a loaded rule alone too.
        foreach (string cell in new[] { "C1", "E1" }) loaded["Data"].SetDataValidationMessages(cell, new ExcelDataValidationMessageOptions { Prompt = "Pick" });
        using ExcelDocument saved = Load(loaded.ToBytes(format));
        Assert.Equal(new[] { true, true, false, false, true }, new[] { "A1", "B1", "C1", "D1", "E1" }
            .Select(cell => Assert.Single(saved["Data"].GetDataValidations(cell)).ShowErrorMessage));
    }

    [Fact]
    public void Typed_lists_stop_at_the_length_that_Excel_keeps() {
        string longest = string.Join(",", Enumerable.Repeat("ab", 1365)); // 4,094 characters
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Data");
        sheet.Range("A1").Validation().List((longest + "c").Split(','));
        ArgumentException refusal = Assert.Throws<ArgumentException>(() => sheet.Range("B1").Validation().List((longest + "cd").Split(',')));
        Assert.Contains("4095", refusal.Message);
        refusal = Assert.Throws<ArgumentException>(() => sheet.UpdateDataValidations("A1", rule => rule.Formula1 = "\"" + longest + "cd\""));
        Assert.Contains("4095", refusal.Message);

        foreach (ExcelFileFormat format in new[] { ExcelFileFormat.Xlsx, ExcelFileFormat.Xlsb }) {
            using ExcelDocument saved = Load(document.ToBytes(format));
            Assert.Equal("\"" + longest + "c\"", Assert.Single(saved["Data"].GetDataValidations()).Formula1);
        }
    }

    [Fact]
    public void A_range_between_function_results_becomes_a_name() {
        using ExcelDocument document = ExcelDocument.Create();
        document.AddSheet("Lists");
        ExcelSheet sheet = document.AddSheet("Data");
        sheet.Range("C3:C5").Validation().ListRange("INDEX($A$1:$A$5,2):$A$4", "Lists");
        sheet.Range("D3:D5").Validation().List("Red");
        sheet.UpdateDataValidations("D3", static rule => rule.Formula1 = "=INDEX($A3:$B3,1):B3");
        sheet.Range("E3").Validation().ListRange("OFFSET($A$1,0,0,3)", "Lists");

        foreach (ExcelFileFormat format in new[] { ExcelFileFormat.Xlsx, ExcelFileFormat.Xlsb }) {
            using ExcelDocument saved = Load(document.ToBytes(format));
            Assert.Equal("ValidationList1", Assert.Single(saved["Data"].GetDataValidations("C3")).Formula1);
            Assert.Equal("ValidationList2", Assert.Single(saved["Data"].GetDataValidations("D3")).Formula1);
            Assert.Equal("OFFSET('Lists'!$A$1,0,0,3)", Assert.Single(saved["Data"].GetDataValidations("E3")).Formula1!.TrimStart('='));
            Assert.Equal("INDEX('Lists'!$A$1:$A$5,2):'Lists'!$A$4", saved.GetNamedRangeText("ValidationList1", saved["Data"]));
            Assert.Null(saved.GetNamedRangeText("ValidationList1", null));
            // Seen from A1: two rows up and, for column B, two columns to the left of D3.
            Assert.Equal("INDEX('Data'!$A1:$B1,1):'Data'!XFC1", saved.GetNamedRangeText("ValidationList2", saved["Data"]));
        }
    }

    [Fact]
    public void A_rule_that_becomes_a_list_gets_a_name_for_its_calculated_range() {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Data");
        sheet.Range("C3").Validation().CustomFormula("INDEX($A$1:$A$5,2):$A$4");
        sheet.UpdateDataValidations("C3", static rule => rule.Type = ExcelDataValidationType.List);
        Assert.Equal("ValidationList1", Assert.Single(sheet.GetDataValidations()).Formula1);
    }

    [Fact]
    public void A_calculated_list_can_use_a_name_of_its_own_sheet() {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Data");
        sheet.SetNamedRange("Choices", "A1:A5", save: false);
        sheet.Range("C3").Validation().List("Red");
        sheet.UpdateDataValidations("C3", static rule => rule.Formula1 = "=INDEX(Choices,1):INDEX(Choices,3)");

        foreach (ExcelFileFormat format in new[] { ExcelFileFormat.Xlsx, ExcelFileFormat.Xlsb }) {
            using ExcelDocument saved = Load(document.ToBytes(format));
            string name = Assert.Single(saved["Data"].GetDataValidations()).Formula1!;
            Assert.Null(saved.GetNamedRangeText(name, null));
            // Excel gives #NAME? in XLSX when the sheet of such a name is missing, also after a conversion.
            using ExcelDocument converted = Load(saved.ToBytes(ExcelFileFormat.Xlsx));
            Assert.Equal("INDEX('Data'!Choices,1):INDEX('Data'!Choices,3)", converted.GetNamedRangeText(name, converted["Data"]));
        }
    }

    [Fact]
    public void A_calculated_list_from_another_sheet_uses_the_names_of_that_sheet() {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet lists = document.AddSheet("Lists"), sheet = document.AddSheet("Data");
        lists.SetNamedRange("Choices", "A1:A5", save: false);
        sheet.SetNamedRange("Choices", "C1:C5", save: false);
        document.SetNamedFormula("Size", "3", save: false);
        sheet.Range("B2").Validation().ListRange("OFFSET(Choices,0,0,Size)", "Lists");

        Assert.Equal("OFFSET('Lists'!Choices,0,0,Size)", Assert.Single(sheet.GetDataValidations()).Formula1!.TrimStart('='));
        foreach (ExcelFileFormat format in new[] { ExcelFileFormat.Xlsx, ExcelFileFormat.Xlsb, ExcelFileFormat.Xls }) {
            using ExcelDocument saved = Load(document.ToBytes(format));
            string source = Assert.Single(saved["Data"].GetDataValidations()).Formula1!.TrimStart('=');
            // A .xls rule holds a formula about another sheet through a name.
            if (format == ExcelFileFormat.Xls) source = saved.GetNamedRangeText(source, saved["Data"])!;
            Assert.Equal("OFFSET(Lists!Choices,0,0,Size)", source.Replace("'", ""));
        }
    }

    [Fact]
    public void Xls_lists_are_stored_the_way_Excel_reads_them() {
        using ExcelDocument document = ExcelDocument.Create();
        document.AddSheet("Lists");
        ExcelSheet sheet = document.AddSheet("Data");
        sheet.SetNamedRange("Choices", "H2:H6", save: false);
        sheet.Range("A2").Validation().List("Red", "Green");
        sheet.Range("B2").Validation().ListRange("$A$1:$A$5", "Lists");
        sheet.Range("C2").Validation().ListNamedRange("Choices");
        sheet.Range("D2").Validation().ListRange("OFFSET($A$1,1,0,3)", "Lists");
        sheet.Range("E2").Validation().CustomFormula("COUNTIF(Lists!$A$1:$A$5,E2)>0");
        sheet.Range("F2").Validation().ListRange("$H$2:$H$6");
        sheet.Range("G2").Validation().ListRange("$A$1:$A$5", "Lists");

        byte[] saved = document.ToBytes(ExcelFileFormat.Xls);
        Assert.True(OfficeCompoundFileReader.TryRead(saved, out OfficeCompoundFile? compound, out _));
        byte[] stream = compound!.Streams["Workbook"].ToArray();
        var rules = new Dictionary<int, string>();
        var names = new List<string>();
        for (int at = 0; at + 4 <= stream.Length; at += 4 + BitConverter.ToUInt16(stream, at + 2)) {
            int type = BitConverter.ToUInt16(stream, at), start = at + 4;
            if (type == 0x18) {
                int text = stream[start + 3] * (1 + (stream[start + 14] & 1));
                names.Add(BitConverter.ToString(stream, start + 15 + text, BitConverter.ToUInt16(stream, start + 4)));
            } else if (type == 0x1be) {
                // Flags, four empty texts, then each formula with its length and an unused field; the first column is the last field but one.
                int end = start + BitConverter.ToUInt16(stream, at + 2);
                rules[BitConverter.ToUInt16(stream, end - 4)] = BitConverter.ToString(stream, start + 20, BitConverter.ToUInt16(stream, start + 16));
            }
        }
        // As in files that Excel wrote: NUL between typed choices, and the reference class for everything that gives cells.
        Assert.Equal("17-09-00-52-65-64-00-47-72-65-65-6E", rules[0]);
        // A rule that refers to another sheet uses a name: Excel drops it otherwise when it saves the file again.
        Assert.Equal("23-02-00-00-00", rules[1]);
        Assert.Equal(rules[1], rules[6]);
        Assert.Equal("23-01-00-00-00", rules[2]);
        Assert.Equal("23-03-00-00-00", rules[3]);
        Assert.Equal("43-04-00-00-00", rules[4]);
        Assert.Equal("25-01-00-05-00-07-00-07-00", rules[5]);
        Assert.Equal("3B-01-00-01-00-05-00-07-00-07-00", names[0]);
        Assert.Equal("3B-00-00-00-00-04-00-00-00-00-00", names[1]);
        Assert.EndsWith("-22-04-4E-00", names[2]);
        Assert.Equal(4, names.Count);

        using ExcelDocument loaded = Load(saved);
        Assert.Equal(new[] { "\"Red,Green\"", "=ValidationList1", "=Choices", "=ValidationList2", "ValidationFormula1", "=$H$2:$H$6", "=ValidationList1" },
            "ABCDEFG".Select(column => Assert.Single(loaded["Data"].GetDataValidations(column + "2")).Formula1));
        Assert.Null(document.GetNamedRangeText("ValidationList1", document["Data"]));
    }

    [Theory]
    [InlineData("INDIRECT(\"$H$2:$H$6\")", false, "=INDIRECT(\"$H$2:$H$6\")")]
    [InlineData("\"Red,Green\"", true, "\"Red,Green\"")]
    public void Only_typed_choices_are_marked_as_typed_in_xls(string source, bool typed, string expected) {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Data");
        sheet.Range("B2").Validation().List("Yes", "No");
        sheet.UpdateDataValidations("B2", rule => rule.Formula1 = source);

        byte[] saved = document.ToBytes(ExcelFileFormat.Xls);
        Assert.True(OfficeCompoundFileReader.TryRead(saved, out OfficeCompoundFile? compound, out _));
        byte[] stream = compound!.Streams["Workbook"].ToArray();
        int at = 0;
        while (BitConverter.ToUInt16(stream, at) != 0x1be) at += 4 + BitConverter.ToUInt16(stream, at + 2);
        Assert.Equal(typed, (BitConverter.ToUInt32(stream, at + 4) & 0x80) != 0);
        using ExcelDocument loaded = Load(saved);
        Assert.Equal(expected, Assert.Single(loaded["Data"].GetDataValidations()).Formula1);
    }

    [Fact]
    public void Xls_lists_from_long_columns_end_at_the_last_row_of_the_format() {
        using ExcelDocument document = ExcelDocument.Create();
        document.AddSheet("Lists");
        ExcelSheet sheet = document.AddSheet("Data");
        sheet.Range("A2").Validation().ListRange("$A:$A", "Lists");
        sheet.Range("B2").Validation().ListRange("$B$1:$B$1048576", "Lists");
        sheet.Range("C2").Validation().ListRange("$H$2:$H$1048576");
        sheet.Range("D2").Validation().ListRange("$A$65537:$A$65540", "Lists");

        OfficeConversionReport? report = null;
        using ExcelDocument saved = Load(document.ToBytes(new ExcelSaveOptions {
            Format = ExcelFileFormat.Xls, LossPolicy = OfficeLossPolicy.Report, OnReport = value => report = value
        }));
        Assert.Equal(new[] { "A2", "B2", "C2" }, saved["Data"].GetDataValidations().Select(static rule => rule.Range).OrderBy(static range => range, StringComparer.Ordinal));
        Assert.Equal("=$H$2:$H$65536", Assert.Single(saved["Data"].GetDataValidations("C2")).Formula1);
        Assert.EndsWith("$A:$A", saved.GetNamedRangeText("ValidationList1", saved["Data"]));
        // The format has no difference between a whole column and all of its rows.
        Assert.EndsWith("$B:$B", saved.GetNamedRangeText("ValidationList2", saved["Data"]));
        Assert.Contains("D2", Assert.Single(report!.Diagnostics).Message);
    }

    [Fact]
    public void Whole_columns_and_rows_in_xls_stay_the_same_for_every_cell() {
        using ExcelDocument document = ExcelDocument.Create();
        document.AddSheet("Lists");
        ExcelSheet sheet = document.AddSheet("Data");
        document.SetNamedFormula("WholeColumn", "Lists!$A:$A", save: false);
        document.SetNamedFormula("WholeRow", "Lists!$1:$1", save: false);
        sheet.Range("A1:A3").ConditionalFormat().Formula("COUNTIF($A:$A,$A1)>1", OfficeColor.Parse("FF0000"));
        sheet.Range("C1:C3").Validation().CustomFormula("COUNTIF(C:C,C1)=1");
        for (int row = 1; row <= 3; row++) {
            sheet.Cell(row, 4).Formula("SUM(A:A)");
            ExcelGridFormula formula = ExcelWorksheetScan.Cells(sheet.GetOrCreateSheetData()).Single(cell => cell.Reference == "D" + row).CellFormula!;
            formula.FormulaType = ExcelFormulaKind.Shared;
            formula.SharedIndex = 0U;
            if (row == 1) formula.Reference = "D1:D3";
            else formula.Text = string.Empty;
        }

        byte[] saved = document.ToBytes(ExcelFileFormat.Xls);
        Assert.True(OfficeCompoundFileReader.TryRead(saved, out OfficeCompoundFile? compound, out _));
        string stream = BitConverter.ToString(compound!.Streams["Workbook"].ToArray());
        // First and last row, then the columns with 0x8000 for a relative row and 0x4000 for a relative column. A row of a
        // whole column that counts as relative moves the range with the cell, so only the first cell gets all of it.
        Assert.Contains("-3B-00-00-00-00-FF-FF-00-00-00-00-", stream);
        Assert.Contains("-3B-00-00-00-00-00-00-00-00-FF-00-", stream);
        Assert.Contains("-25-00-00-FF-FF-00-00-00-00-", stream);
        Assert.Contains("-2D-00-00-FF-FF-00-40-00-40-", stream);
        Assert.Contains("-2D-00-00-FF-FF-FD-7F-FD-7F-", stream);

        using ExcelDocument loaded = Load(saved);
        Assert.EndsWith("$A:$A", loaded.GetNamedRangeText("WholeColumn"));
        Assert.EndsWith("$1:$1", loaded.GetNamedRangeText("WholeRow"));
        Assert.Contains("COUNTIF(C:C,C1)=1", Assert.Single(loaded["Data"].GetDataValidations()).Formula1);
        Assert.Contains("COUNTIF($A:$A,$A1)>1", Encoding.UTF8.GetString(PackageEntries.ReadBytes(loaded.ToBytes(ExcelFileFormat.Xlsx), "xl/worksheets/sheet2.xml")).Replace("&gt;", ">"));
    }

    [Theory]
    [InlineData("A:A", "00-00-FF-FF-FE-40-FE-40", "00-00-FF-FF-FE-7F-FE-7F", "XFC:XFC")]
    [InlineData("1:1", "FE-FF-FE-FF-00-80-FF-80", "FE-FF-FE-FF-00-80-FF-80", "1048575:1048575")]
    [InlineData("A1:A5", "FE-FF-02-00-FE-C0-FE-C0", "FE-FF-02-00-FE-FF-FE-FF", "XFC1048575:XFC3")]
    public void Relative_ranges_in_xls_count_from_the_cell_of_the_rule(string range, string inName, string inRule, string fromA1) {
        using ExcelDocument document = ExcelDocument.Create();
        document.AddSheet("Lists");
        ExcelSheet sheet = document.AddSheet("Data");
        sheet.Range("C3:D4").Validation().ListRange("=" + range, "Lists");
        sheet.Range("C3:D4").ConditionalFormat().Formula("COUNTIF(" + range + ",C3)>1", OfficeColor.Parse("FF0000"));
        document.SetNamedFormula("Mine", "Lists!" + fromA1, save: false);

        byte[] saved = document.ToBytes(ExcelFileFormat.Xls);
        Assert.True(OfficeCompoundFileReader.TryRead(saved, out OfficeCompoundFile? compound, out _));
        string stream = BitConverter.ToString(compound!.Streams["Workbook"].ToArray());
        // Seen from C3, column A and row 1 are two back: the second column of the rule gets the next column of the list.
        // The name of the rule and the one defined above are the same reference to the sheet Lists.
        Assert.Equal(3, stream.Split(new[] { "-3B-00-00-" + inName }, StringSplitOptions.None).Length);
        Assert.Contains("-2D-" + inRule, stream);

        using ExcelDocument loaded = Load(saved);
        Assert.Equal("Lists!" + fromA1, loaded.GetNamedRangeText("Mine")!.Replace("'", ""));
        Assert.Equal("Lists!" + fromA1, loaded.GetNamedRangeText("ValidationList1", loaded["Data"])!.Replace("'", ""));
    }

    [Fact]
    public void An_xls_save_reports_every_reason_and_keeps_the_other_rules() {
        using ExcelDocument document = ExcelDocument.Create();
        // The report counts a reason as seen when it names the cell. Neither the sheet name nor "BIFF8" does that.
        ExcelSheet sheet = document.AddSheet("F8 B65537");
        foreach (string cell in new[] { "B65537", "F8", "C1" }) sheet.Range(cell).Validation().List("Red", "Green");
        // The record holds 8,224 bytes, two for each character.
        sheet.UpdateDataValidations("F8", static rule => { rule.Prompt = new string('p', 5000); rule.ShowInputMessage = true; });

        OfficeConversionReport? report = null;
        using ExcelDocument saved = Load(document.ToBytes(new ExcelSaveOptions {
            Format = ExcelFileFormat.Xls, LossPolicy = OfficeLossPolicy.Report, OnReport = value => report = value
        }));
        Assert.Equal("C1", Assert.Single(saved["F8 B65537"].GetDataValidations()).Range);
        OfficeDiagnostic finding = Assert.Single(report!.Diagnostics, static item => item.Code == "xls-write-data-validation");
        Assert.Contains("B65537, F8", finding.Message);
        Assert.Equal(2, finding.Message.Split(new[] { "does not yet support" }, StringSplitOptions.None).Length - 1);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void A_list_that_Excel_refuses_stays_in_its_own_format_only(bool typed) {
        string source = typed ? "\"" + new string('x', 4096) + "\"" : Refused;
        byte[] xlsx = PackageEntries.Replace(CreateLists(ExcelFileFormat.Xlsx), "xl/worksheets/sheet2.xml", Encoding.UTF8.GetBytes(
            Encoding.UTF8.GetString(PackageEntries.ReadBytes(CreateLists(ExcelFileFormat.Xlsx), "xl/worksheets/sheet2.xml")).Replace("\"Red,Green\"", source)));
        using ExcelDocument workbook = Load(xlsx);
        workbook["Data"].CellValue(9, 9, "edited");
        AssertSource(source, workbook.ToBytes(ExcelFileFormat.Xlsx));
        AssertLeftOut(workbook, ExcelFileFormat.Xlsb);
        AssertLeftOut(workbook, ExcelFileFormat.Xls);

        using ExcelDocument binary = Load(CreateLists(ExcelFileFormat.Xlsb));
        var rule = ExcelSheet.EnumerateDataValidationRules(binary["Data"].WorksheetMetadataRoot).First().Item1;
        rule.Child(OfficeXmlNamespaces.SpreadsheetML, "formula1").SetInnerText(source);
        binary["Data"].CellValue(9, 9, "edited");
        byte[] xlsb = binary.ToBytes(ExcelFileFormat.Xlsb);
        AssertSource(source, xlsb);
        using ExcelDocument loaded = Load(xlsb);
        AssertLeftOut(loaded, ExcelFileFormat.Xlsx);
        AssertSource(source, loaded.ToBytes(ExcelFileFormat.Xlsb));
        AssertLeftOut(loaded, ExcelFileFormat.Xlsx);

        void AssertSource(string expected, byte[] saved) {
            using ExcelDocument document = Load(saved);
            Assert.Equal(expected.Replace("'", ""), Assert.Single(document["Data"].GetDataValidations("B2")).Formula1!.Replace("'", ""));
        }
        void AssertLeftOut(ExcelDocument document, ExcelFileFormat format) {
            Assert.Throws<OfficeConversionException>(() => document.ToBytes(format));
            OfficeConversionReport? report = null;
            using ExcelDocument saved = Load(document.ToBytes(new ExcelSaveOptions { Format = format, LossPolicy = OfficeLossPolicy.Report, OnReport = value => report = value }));
            Assert.Equal("C2", Assert.Single(saved["Data"].GetDataValidations()).Range);
            Assert.Contains(report!.Diagnostics, static finding => finding.LossKind == OfficeConversionLossKind.Omission && (finding.Message.Contains("Excel refuses") || finding.Message.Contains("is left out")));
            Assert.Equal(2, document["Data"].GetDataValidations().Count);
        }
    }

    private static byte[] CreateLists(ExcelFileFormat format) {
        using ExcelDocument document = ExcelDocument.Create();
        document.AddSheet("Lists");
        ExcelSheet sheet = document.AddSheet("Data");
        sheet.Range("B2").Validation().List("Red", "Green");
        sheet.Range("C2").Validation().List("Yes", "No");
        return document.ToBytes(format);
    }

    private static ExcelDocument Load(byte[] workbook) => ExcelDocument.Load(new MemoryStream(workbook));
}
