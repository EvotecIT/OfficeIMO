using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests;

/// <summary>What a native .xls or .xlsb save does with content the format can't hold, under each loss policy.</summary>
public class ExcelBinaryWriteLossTests {
    [Theory]
    [InlineData(ExcelFileFormat.Xls)]
    [InlineData(ExcelFileFormat.Xlsb)]
    public void Default_policy_refuses_listing_every_finding_and_leaves_the_destination_untouched(ExcelFileFormat format) {
        using ExcelDocument document = CreateWorkbookWithLoss();
        byte[] untouched = { 1, 2, 3 };
        using var destination = new MemoryStream();
        destination.Write(untouched, 0, untouched.Length);

        OfficeConversionException refusal = Assert.Throws<OfficeConversionException>(() =>
            document.Save(destination, new ExcelSaveOptions { Format = format }));

        Assert.Equal(untouched, destination.ToArray());
        AssertListsEachLossOnce(refusal.Report);
        Assert.Contains(refusal.Report.Diagnostics, finding => finding.Location == null);
        Assert.Contains(refusal.Report.Diagnostics, finding => finding.Location == "sheet:Data");
    }

    [Theory]
    [InlineData(ExcelFileFormat.Xls)]
    [InlineData(ExcelFileFormat.Xlsb)]
    public void Report_policy_writes_a_file_without_that_content_and_lists_each_loss_once(ExcelFileFormat format) {
        using ExcelDocument document = CreateWorkbookWithLoss();
        OfficeConversionReport refused = Assert.Throws<OfficeConversionException>(() =>
            document.ToBytes(new ExcelSaveOptions { Format = format })).Report;
        using var written = new MemoryStream();

        OfficeConversionReport report = document.Save(written,
            new ExcelSaveOptions { Format = format, LossPolicy = OfficeLossPolicy.Report });

        AssertListsEachLossOnce(report);
        Assert.Equal(
            refused.Diagnostics.Select(static finding => (finding.Code, finding.Location)),
            report.Diagnostics.Where(static finding => finding.LossKind == OfficeConversionLossKind.Omission)
                .Select(static finding => (finding.Code, finding.Location)));
        using ExcelDocument reopened = ExcelDocument.Load(new MemoryStream(written.ToArray()));
        Assert.Equal(new[] { "Data", "Other" }, reopened.Sheets.Select(static sheet => sheet.Name));
        Assert.Equal(7d, reopened.Sheets[0].Cell(1, 1).GetValue<double>());
    }

    [Theory]
    [InlineData(ExcelFileFormat.Xls)]
    [InlineData(ExcelFileFormat.Xlsb)]
    public void OnReport_fires_once_for_a_save_that_leaves_content_out_and_for_one_that_refuses(ExcelFileFormat format) {
        using ExcelDocument document = CreateWorkbookWithLoss();
        var reports = new List<OfficeConversionReport>();

        document.ToBytes(new ExcelSaveOptions { Format = format, LossPolicy = OfficeLossPolicy.Report, OnReport = reports.Add });
        Assert.True(Assert.Single(reports).HasLoss);

        reports.Clear();
        Assert.Throws<OfficeConversionException>(() => document.ToBytes(new ExcelSaveOptions { Format = format, OnReport = reports.Add }));
        Assert.True(Assert.Single(reports).HasLoss);
    }

    // A custom XML part (workbook content) and, on two worksheets, formulas calling a function neither binary
    // format can encode, each with a cached result.
    private static ExcelDocument CreateWorkbookWithLoss() {
        using ExcelDocument created = ExcelDocument.Create();
        ExcelSheet data = created.AddSheet("Data");
        data.Cell(1, 1).Value(7d);
        data.Cell(1, 2).Value(14d);
        data.Cell(1, 2).Formula("UNKNOWNFUNCTION(A1)");
        data.Cell(2, 2).Value(21d);
        data.Cell(2, 2).Formula("UNKNOWNFUNCTION(A1)+7");
        ExcelSheet other = created.AddSheet("Other");
        other.Cell(1, 1).Value(3d);
        other.Cell(1, 1).Formula("UNKNOWNFUNCTION(1)");
        return SdkPackageSnapshot.EditAndLoad(created, package => {
            CustomXmlPart part = package.WorkbookPart!.AddCustomXmlPart(CustomXmlPartType.CustomXml);
            using var xml = new MemoryStream(System.Text.Encoding.UTF8.GetBytes("<metadata><owner>OfficeIMO</owner></metadata>"));
            part.FeedData(xml);
        });
    }

    private static void AssertListsEachLossOnce(OfficeConversionReport report) {
        OfficeDiagnostic[] loss = report.Diagnostics.Where(static finding => finding.LossKind == OfficeConversionLossKind.Omission).ToArray();
        Assert.NotEmpty(loss);
        Assert.Equal(loss.Length, loss.Select(static finding => (finding.Code, finding.Location)).Distinct().Count());
    }
}
