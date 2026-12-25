using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Drawing;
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
        OfficeDiagnostic formulas = Assert.Single(refusal.Report.Diagnostics,
            finding => finding.Location == "sheet:Data" && finding.Details.ContainsKey("cells"));
        Assert.Equal("B1, B2", formulas.Details["cells"]);
        Assert.Contains("B2", formulas.Message, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData(".xls")]
    [InlineData(".xlsb")]
    public void PreferEditable_conversion_writes_the_editable_workbook_and_StrictNative_lists_every_omission(string extension) {
        string directory = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(directory);
        try {
            string source = Path.Combine(directory, "source.xlsx");
            string destination = Path.Combine(directory, "converted" + extension);
            using (ExcelDocument document = CreateWorkbookWithLoss()) document.Save(source);

            // StrictNative refuses and lists every omission, not only the first.
            ExcelDocumentConversionException blocked = Assert.Throws<ExcelDocumentConversionException>(() =>
                ExcelDocument.Convert(source, destination, new ExcelDocumentConversionOptions()));
            Assert.Equal(OfficeConversionFailureReason.DataLossBlocked, blocked.Reason);
            Assert.Contains(blocked.Result.Report.NativeDiagnostics, finding => finding.Code.EndsWith("-write-package-part", StringComparison.Ordinal));
            Assert.Contains(blocked.Result.Report.NativeDiagnostics, finding => finding.Code.EndsWith("-write-formula", StringComparison.Ordinal));
            Assert.False(File.Exists(destination));

            ExcelDocumentConversionResult converted = ExcelDocument.Convert(source, destination,
                new ExcelDocumentConversionOptions { CompatibilityMode = OfficeCompatibilityMode.PreferEditable });
            Assert.Contains(converted.Report.NativeDiagnostics, finding => finding.Code.EndsWith("-write-package-part", StringComparison.Ordinal)
                && finding.LossKind == OfficeConversionLossKind.Omission);
            Assert.DoesNotContain(converted.Report.NativeDiagnostics, finding => finding.Code == "excel-binary-writer-cell-raster-fallback");
            using ExcelDocument reopened = ExcelDocument.Load(destination);
            Assert.Equal(7d, reopened["Data"].Cell(1, 1).GetValue<double>());
        } finally {
            Directory.Delete(directory, recursive: true);
        }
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

    [Fact]
    public void Drawing_edits_to_a_loaded_xlsb_follow_the_loss_policy() {
        byte[] source;
        using (ExcelDocument created = ExcelDocument.Create()) {
            ExcelSheet sheet = created.AddSheet("Data");
            sheet.Cell(1, 1).Value(7d);
            sheet.Cell(2, 1).Value("Styled").Bold();
            source = created.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb });
        }
        using ExcelDocument loaded = ExcelDocument.Load(new MemoryStream(source));
        var image = new OfficeRasterImage(4, 2, OfficeColor.Transparent);
        image.Fill(OfficeColor.Blue);
        loaded["Data"].AddImage(3, 2, OfficePngWriter.Encode(image), new ExcelImageOptions { ContentType = "image/png" });
        var reports = new List<OfficeConversionReport>();

        OfficeConversionException refusal = Assert.Throws<OfficeConversionException>(() =>
            loaded.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb, OnReport = reports.Add }));
        Assert.True(Assert.Single(reports).HasLoss);
        Assert.Single(refusal.Report.Diagnostics, finding => finding.LossKind == OfficeConversionLossKind.Omission);

        reports.Clear();
        byte[] written = loaded.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb, LossPolicy = OfficeLossPolicy.Report, OnReport = reports.Add });
        Assert.True(Assert.Single(reports).HasLoss);
        using ExcelDocument reopened = ExcelDocument.Load(new MemoryStream(written));
        Assert.Equal(7d, reopened["Data"].Cell(1, 1).GetValue<double>());
        Assert.Equal("Styled", reopened["Data"].GetCellText(reopened["Data"].TryGetExistingCell(2, 1)!));
        Assert.Empty(reopened.ValidateDocument());
    }

    [Theory]
    [InlineData(ExcelFileFormat.Xls, "promptedSolutions")]
    [InlineData(ExcelFileFormat.Xlsb, "allowRefreshQuery")]
    public void Workbook_settings_the_format_cant_write_are_reported_by_name(ExcelFileFormat format, string setting) {
        using ExcelDocument document = LoadWithWorkbookProperties(setting + "=\"1\" backupFile=\"1\"");

        OfficeConversionException refusal = Assert.Throws<OfficeConversionException>(() =>
            document.ToBytes(new ExcelSaveOptions { Format = format }));

        OfficeDiagnostic settings = Assert.Single(refusal.Report.Diagnostics, finding => finding.Message.Contains(setting));
        Assert.Null(settings.Location);
        if (format == ExcelFileFormat.Xlsb) Assert.DoesNotContain("backupFile", settings.Message);
        byte[] written = document.ToBytes(new ExcelSaveOptions { Format = format, LossPolicy = OfficeLossPolicy.Report });
        using ExcelDocument reopened = ExcelDocument.Load(new MemoryStream(written));
        Assert.Equal(7d, reopened["Data"].Cell(1, 1).GetValue<double>());
    }

    [Theory]
    [InlineData(OfficeLossPolicy.Fail)]
    [InlineData(OfficeLossPolicy.Report)]
    public void Changing_the_date_system_of_a_loaded_xlsb_keeps_its_dates(OfficeLossPolicy policy) {
        var date = new DateTime(2024, 2, 29);
        byte[] xlsb;
        using (ExcelDocument created = ExcelDocument.Create()) {
            created.AddSheet("Dates").Cell(1, 1).Value(date);
            created.AddSheet("Other").Cell(1, 1).Value(new DateTime(2020, 1, 1));
            xlsb = created.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb });
        }
        using ExcelDocument document = ExcelDocument.Load(new MemoryStream(xlsb));
        document.DateSystem = ExcelDateSystem.NineteenFour;

        byte[] written = document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb, LossPolicy = policy });

        using ExcelDocument reopened = ExcelDocument.Load(new MemoryStream(written));
        Assert.Equal(ExcelDateSystem.NineteenFour, reopened.DateSystem);
        Assert.Equal(date, DateAt(reopened["Dates"]));
        Assert.Equal(new DateTime(2020, 1, 1), DateAt(reopened["Other"]));
    }

    private static DateTime? DateAt(ExcelSheet sheet) {
        Assert.True(sheet.TryGetCellValueSnapshot(1, 1, out ExcelNativeCellValueInfo? value));
        return value!.DateTimeValue;
    }

    [Fact]
    public void Formulas_naming_a_left_out_table_keep_their_cached_value() {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Data");
        sheet.Cell(1, 1).Value("Amount");
        sheet.Cell(2, 1).Value(3d);
        sheet.Cell(3, 1).Value(4d);
        sheet.AddTable("A1:A3", name: "Sales");
        OfficeIMO.Excel.OpenXml.ExcelPartRef.Worksheet(sheet).PartsOfKind(OfficeIMO.Excel.OpenXml.ExcelPartKind.Table).Single().Root
            .SetAttribute("connectionId", "1");
        sheet.Cell(1, 3).Formula("SUM(Sales[Amount])");
        document.Calculate();
        Assert.True(sheet.TryGetCachedFormulaValue(1, 3, out string? cached));
        Assert.Equal("7", cached);
        var reports = new List<OfficeConversionReport>();

        byte[] written = document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb, LossPolicy = OfficeLossPolicy.Report, OnReport = reports.Add });

        var findings = Assert.Single(reports).Diagnostics;
        Assert.Contains(findings, finding => finding.Code == "xlsb-write-table");
        Assert.Contains(findings, finding => finding.Code == "xlsb-write-formula" && finding.Message.Contains("Sales[Amount]"));
        using ExcelDocument reopened = ExcelDocument.Load(new MemoryStream(written));
        Assert.Equal(7d, reopened["Data"].Cell(1, 3).GetValue<double>());
        Assert.Null(reopened["Data"].GetFormulaText(1, 3));
    }

    [Fact]
    public void Formulas_reaching_another_workbook_keep_their_cached_value_and_local_formulas_still_encode() {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Data");
        sheet.Cell(1, 1).Value(5d);
        sheet.Cell(1, 2).Value(10d);
        sheet.Cell(1, 2).Formula("A1*2");
        sheet.Cell(1, 3).Value(9d);
        sheet.Cell(1, 3).Formula("[Book2.xlsx]Sheet1!A1");
        var reports = new List<OfficeConversionReport>();

        byte[] written = document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb, LossPolicy = OfficeLossPolicy.Report, OnReport = reports.Add });

        Assert.Contains(Assert.Single(reports).Diagnostics, finding => finding.Code == "xlsb-write-formula" && finding.Message.Contains("other workbooks") && finding.Message.Contains("C1"));
        Assert.DoesNotContain(reports[0].Diagnostics, finding => finding.Code.StartsWith("xls-", StringComparison.Ordinal));
        using ExcelDocument reopened = ExcelDocument.Load(new MemoryStream(written));
        Assert.Equal("A1*2", reopened["Data"].GetFormulaText(1, 2));
        Assert.Equal(9d, reopened["Data"].Cell(1, 3).GetValue<double>());
        Assert.Null(reopened["Data"].GetFormulaText(1, 3));
    }

    [Fact]
    public void Conditional_formats_leave_with_the_formatting_they_point_at() {
        using ExcelDocument created = ExcelDocument.Create();
        ExcelSheet sheet = created.AddSheet("Data");
        sheet.Cell(1, 1).Value(5d);
        sheet.Cell(2, 1).Value(15d);
        sheet.AddConditionalFormattingRule(new ExcelConditionalFormat {
            Range = "A1:A2", Type = ExcelConditionalFormatType.Expression, Formulas = new[] { "A1>10" }, DifferentialFillColor = OfficeColor.Parse("#C6EFCE")
        });
        // A cell border with an inner line has no place in the binary format.
        using ExcelDocument document = SdkPackageSnapshot.EditAndLoad(created, package =>
            package.WorkbookPart!.WorkbookStylesPart!.Stylesheet!.Borders!.Append(new Border(new VerticalBorder { Style = BorderStyleValues.Thin })));
        var reports = new List<OfficeConversionReport>();

        byte[] written = document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb, LossPolicy = OfficeLossPolicy.Report, OnReport = reports.Add });

        var findings = Assert.Single(reports).Diagnostics;
        Assert.Contains(findings, finding => finding.Code == "xlsb-write-style");
        Assert.Contains(findings, finding => finding.Code == "xlsb-write-conditional-formatting");
        using ExcelDocument reopened = ExcelDocument.Load(new MemoryStream(written));
        Assert.Empty(reopened["Data"].GetConditionalFormattingRules());
        Assert.Equal(15d, reopened["Data"].Cell(2, 1).GetValue<double>());
        Assert.Empty(reopened.ValidateDocument());
    }

    private static ExcelDocument LoadWithWorkbookProperties(string attributes) {
        byte[] xlsx;
        using (ExcelDocument created = ExcelDocument.Create()) {
            created.AddSheet("Data").Cell(1, 1).Value(7d);
            xlsx = created.ToBytes();
        }
        using var package = new MemoryStream();
        package.Write(xlsx, 0, xlsx.Length);
        using (var archive = new System.IO.Compression.ZipArchive(package, System.IO.Compression.ZipArchiveMode.Update, leaveOpen: true)) {
            System.IO.Compression.ZipArchiveEntry entry = archive.GetEntry("xl/workbook.xml")!;
            string xml;
            using (var reader = new StreamReader(entry.Open())) xml = reader.ReadToEnd();
            // The generated part may use a namespace prefix, such as x:sheets.
            System.Text.RegularExpressions.Match sheets = System.Text.RegularExpressions.Regex.Match(xml, "<(\\w+:)?sheets[ >]");
            Assert.True(sheets.Success);
            Assert.DoesNotContain("workbookPr", xml);
            xml = xml.Insert(sheets.Index, "<" + sheets.Groups[1].Value + "workbookPr " + attributes + "/>");
            entry.Delete();
            using var writer = new StreamWriter(archive.CreateEntry("xl/workbook.xml").Open(), new System.Text.UTF8Encoding(false));
            writer.Write(xml);
        }
        return ExcelDocument.Load(new MemoryStream(package.ToArray()));
    }

    // Workbook content (custom XML, which .xls leaves out, and a part of an unknown kind, which .xlsb leaves out) and, on two
    // worksheets, formulas calling a function neither binary format can encode, each with a cached result.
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
            ExtendedPart part = package.WorkbookPart!.AddExtendedPart("urn:example:relationships/metadata", "application/xml", ".xml");
            CustomXmlPart custom = package.WorkbookPart.AddCustomXmlPart(CustomXmlPartType.CustomXml);
            foreach (OpenXmlPart target in new OpenXmlPart[] { part, custom }) {
                using var xml = new MemoryStream(System.Text.Encoding.UTF8.GetBytes("<metadata><owner>OfficeIMO</owner></metadata>"));
                target.FeedData(xml);
            }
        });
    }

    private static void AssertListsEachLossOnce(OfficeConversionReport report) {
        OfficeDiagnostic[] loss = report.Diagnostics.Where(static finding => finding.LossKind == OfficeConversionLossKind.Omission).ToArray();
        Assert.NotEmpty(loss);
        Assert.Equal(loss.Length, loss.Select(static finding => (finding.Code, finding.Location)).Distinct().Count());
    }
}
