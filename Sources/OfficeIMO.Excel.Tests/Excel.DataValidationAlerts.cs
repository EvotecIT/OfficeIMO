using System.Text;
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
    public void A_calculated_list_can_use_a_name_of_its_own_sheet() {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Data");
        sheet.SetNamedRange("Choices", "A1:A5", save: false);
        sheet.Range("C3").Validation().List("Red");
        sheet.UpdateDataValidations("C3", static rule => rule.Formula1 = "=INDEX(Choices,1):INDEX(Choices,3)");

        foreach (ExcelFileFormat format in new[] { ExcelFileFormat.Xlsx, ExcelFileFormat.Xlsb }) {
            using ExcelDocument saved = Load(document.ToBytes(format));
            string name = Assert.Single(saved["Data"].GetDataValidations()).Formula1!;
            Assert.Equal("INDEX(Choices,1):INDEX(Choices,3)", saved.GetNamedRangeText(name, saved["Data"]));
            Assert.Null(saved.GetNamedRangeText(name, null));
        }
    }

    [Fact]
    public void An_xls_save_reports_every_reason_and_keeps_the_other_rules() {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Data");
        foreach (string cell in new[] { "A1", "B65537", "C1" }) sheet.Range(cell).Validation().List("Red", "Green");
        // The record holds 8,224 bytes, two for each character.
        sheet.UpdateDataValidations("A1", static rule => { rule.Prompt = new string('p', 5000); rule.ShowInputMessage = true; });

        OfficeConversionReport? report = null;
        using ExcelDocument saved = Load(document.ToBytes(new ExcelSaveOptions {
            Format = ExcelFileFormat.Xls, LossPolicy = OfficeLossPolicy.Report, OnReport = value => report = value
        }));
        Assert.Equal("C1", Assert.Single(saved["Data"].GetDataValidations()).Range);
        OfficeDiagnostic finding = Assert.Single(report!.Diagnostics, static item => item.Code == "xls-write-data-validation");
        Assert.Contains("A1, B65537", finding.Message);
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
