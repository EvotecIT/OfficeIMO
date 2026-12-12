using System.Text;
using System.Xml.Linq;
using OfficeIMO.Core.Internal;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Excel;
using OfficeIMO.Reporting.Model;
using OfficeIMO.Reporting.Pdf;
using OfficeIMO.Reporting.Rdl;
using OfficeIMO.Pdf;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    [Fact]
    public void HierarchyVisitsParentsFirstAndKeepsPicturesAndRulesAligned() {
        var definition = HierarchyReport();
        using var rows = definition.CreateDataTable("Records");
        var image = EmbeddedBitmap();
        string encoded = Convert.ToBase64String(image);
        rows.Rows.Add(6, 1, encoded);
        rows.Rows.Add(2, 4, DBNull.Value);
        rows.Rows.Add(4, DBNull.Value, encoded);
        rows.Rows.Add(1, 4, encoded);
        rows.Rows.Add(7, DBNull.Value, DBNull.Value);
        var options = new ReportRunOptions();
        options.SetData("Records", rows);
        var result = definition.Compile(ReportOutputs.DataXml | ReportOutputs.DataJson | ReportOutputs.TabularXlsx | ReportOutputs.Pdf)
            .Prepare(options).Run();
        using var data = result.CopyData("Records");
        Assert.Equal(new[] { 4, 1, 6, 2, 7 }, data.Rows.Cast<System.Data.DataRow>().Select(row => (int)row[0]));
        using var xml = new MemoryStream();
        result.SaveAsDataXml(xml);
        xml.Position = 0;
        var depths = new[] { 0, 1, 2, 1, 0 };
        Assert.Equal(depths, XDocument.Load(xml).Descendants("Group").Select(item => (int)item.Attribute("hierarchyDepth")!));
        using var json = new MemoryStream();
        result.SaveAsDataJson(json);
        Assert.Contains("\"hierarchyDepth\":2", Encoding.UTF8.GetString(json.ToArray()));
        var page = Assert.Single(result.Pages);
        var pictures = page.Items.OfType<PlacedReportImage>().ToArray();
        Assert.Equal(new double[] { 10, 25, 40 }, pictures.Select(item => item.Rectangle.Left));
        Assert.All(pictures, picture => Assert.Equal(image, picture.Bytes));
        var lines = page.Items.OfType<PlacedReportRule>().ToArray();
        Assert.Equal(depths.Select(depth => 10d + depth * 15), lines.Select(line => line.Rectangle.Left));
        Assert.All(lines, line => Assert.Equal(440, line.Rectangle.Left + line.Rectangle.Width));
        using var pdf = new MemoryStream();
        result.SaveAsPdf(pdf);
        using var document = PdfDocument.Load(pdf.ToArray());
        Assert.NotEmpty(document.Pages);
        using var workbook = new MemoryStream();
        result.SaveAsTabularXlsx(workbook);
        using var package = new System.IO.Compression.ZipArchive(workbook, System.IO.Compression.ZipArchiveMode.Read);
        using var sheet = package.GetEntry("xl/worksheets/sheet1.xml")!.Open();
        Assert.Equal(3, XDocument.Load(sheet).Descendants().Count(item => !item.HasElements && item.Value == encoded));
        using var rdl = new MemoryStream();
        var error = Assert.Throws<OfficeConversionException>(() => RdlReport.Save(definition, rdl, OfficeConversionLossPolicy.Allow));
        Assert.Contains(error.Report.Diagnostics, item => item.Code == "RDL_EXPORT_CRYSTAL_LAYOUT");
        Assert.Empty(rdl.ToArray());
    }

    [Theory]
    [InlineData(2, 4)]
    [InlineData(2, 2)]
    [InlineData(1, 1)]
    [InlineData(null, 1)]
    public void HierarchyRejectsMissingCyclicDuplicateOrNullIdentifiers(int? id, int parent) {
        var definition = HierarchyReport();
        using var rows = definition.CreateDataTable("Records");
        rows.Rows.Add(1, DBNull.Value, DBNull.Value);
        rows.Rows.Add(id, parent, DBNull.Value);
        var options = new ReportRunOptions();
        options.SetData("Records", rows);
        Assert.Equal("REPORT_GROUP_HIERARCHY", Assert.Throws<ReportException>(() =>
            definition.Compile(ReportOutputs.TabularXlsx).Prepare(options).Run()).Code);
    }

    [Theory]
    [InlineData("file:///sample.bmp")]
    [InlineData("YWJjZA==")]
    public void HierarchyRejectsInvalidRecordPictures(string image) {
        var definition = HierarchyReport();
        using var rows = definition.CreateDataTable("Records");
        rows.Rows.Add(1, DBNull.Value, image);
        var options = new ReportRunOptions();
        options.SetData("Records", rows);
        Assert.Equal("CRYSTAL_RECORD_PICTURE", Assert.Throws<ReportException>(() =>
            definition.Compile(ReportOutputs.Pdf).Prepare(options).Run()).Code);
    }

    [Fact]
    public void HierarchyRejectsInvalidParentBindingAndIndentOverflow() {
        Assert.Equal("CRYSTAL_DATA_UNSUPPORTED", Assert.Throws<ReportException>(() => HierarchyReport(parent: 0)).Code);
        var definition = HierarchyReport(indent: 8000);
        using var rows = definition.CreateDataTable("Records");
        rows.Rows.Add(1, DBNull.Value, DBNull.Value);
        rows.Rows.Add(2, 1, Convert.ToBase64String(EmbeddedBitmap()));
        var options = new ReportRunOptions();
        options.SetData("Records", rows);
        Assert.Equal("REPORT_GROUP_HIERARCHY", Assert.Throws<ReportException>(() =>
            definition.Compile(ReportOutputs.Pdf).Prepare(options).Run()).Code);
    }

    [Fact]
    public void HierarchyWorkAndPictureGeometryAreBounded() {
        var definition = HierarchyReport();
        using var rows = definition.CreateDataTable("Records");
        var image = EmbeddedBitmap();
        rows.Rows.Add(4, DBNull.Value, Convert.ToBase64String(image));
        var options = new ReportRunOptions { MaxWork = 5000 };
        options.SetData("Records", rows);
        var plan = definition.Compile(ReportOutputs.Pdf);
        Assert.Equal("REPORT_WORK_LIMIT", Assert.Throws<ReportException>(() => plan.Prepare(options).Run()).Code);
        // Keep the byte length unchanged but change 80 x 20 into a 40 x 40 source.
        BitConverter.GetBytes(40).CopyTo(image, 18);
        BitConverter.GetBytes(40).CopyTo(image, 22);
        rows.Rows[0][2] = Convert.ToBase64String(image);
        var normal = new ReportRunOptions();
        normal.SetData("Records", rows);
        Assert.Equal("CRYSTAL_RECORD_PICTURE", Assert.Throws<ReportException>(() => plan.Prepare(normal).Run()).Code);
    }

    [Theory]
    [InlineData(3199, false)]
    [InlineData(3200, true)]
    public void HierarchyPixelLimitIsSharedAcrossRowsAndIndependentAcrossRuns(int pixels, bool fits) {
        var definition = HierarchyReport(limits: new OfficeLegacyImportLimits { MaxImagePixels = pixels });
        using var rows = definition.CreateDataTable("Records");
        var bitmap = EmbeddedBitmap();
        rows.Rows.Add(4, DBNull.Value, Convert.ToBase64String(bitmap));
        bitmap[bitmap.Length - 1] ^= 0x7f;
        rows.Rows.Add(1, 4, Convert.ToBase64String(bitmap));
        var options = new ReportRunOptions();
        options.SetData("Records", rows);
        var prepared = definition.Compile(ReportOutputs.Pdf).Prepare(options);
        for (int i = 0; i < 2; i++) {
            if (fits) {
                Assert.Equal(2, Assert.Single(prepared.Run().Pages).Items.OfType<PlacedReportImage>().Count());
            } else {
                Assert.Equal("CRYSTAL_RECORD_PICTURE", Assert.Throws<ReportException>(() => prepared.Run()).Code);
            }
        }
    }

    [Fact]
    public void HierarchyPictureByteLimitIncludesImportedDefinitionAndDecodedRows() {
        var bitmap = EmbeddedBitmap();
        // Exactly two raw bitmaps and their rasters leave no space for the imported definition.
        var limit = new OfficeLegacyImportLimits { MaxResourceBytes = 2 * (bitmap.Length + 80 * 20 * 4) };
        var definition = HierarchyReport(limits: limit);
        using var rows = definition.CreateDataTable("Records");
        rows.Rows.Add(4, DBNull.Value, Convert.ToBase64String(bitmap));
        var one = new ReportRunOptions();
        one.SetData("Records", rows);
        var plan = definition.Compile(ReportOutputs.Pdf);
        Assert.Single(Assert.Single(plan.Prepare(one).Run().Pages).Items.OfType<PlacedReportImage>());
        bitmap[bitmap.Length - 1] ^= 0x7f;
        rows.Rows.Add(1, 4, Convert.ToBase64String(bitmap));
        var both = new ReportRunOptions();
        both.SetData("Records", rows);
        Assert.Equal("CRYSTAL_RECORD_PICTURE", Assert.Throws<ReportException>(() => plan.Prepare(both).Run()).Code);
    }

    [Fact]
    public void HierarchyDoesNotPrintEncodedPicturesAsScalarFields() {
        var definition = HierarchyReport(text: StandaloneGroupName("Accounts.Photo", 0, 2), pictureAsText: true);
        Assert.Equal("CRYSTAL_PRINT_UNSUPPORTED", Assert.Throws<ReportException>(() => definition.Compile(ReportOutputs.Pdf)).Code);
    }

    [Fact]
    public void HierarchyIndentIncludesThePaintedShadow() {
        var definition = HierarchyReport(text: StandaloneGroupName("Accounts.Label", 0, 3, left: 7000, width: 1300, shadow: true));
        using var rows = definition.CreateDataTable("Records");
        rows.Rows.Add(4, DBNull.Value, DBNull.Value, "Parent");
        rows.Rows.Add(1, 4, DBNull.Value, "Child");
        var options = new ReportRunOptions();
        options.SetData("Records", rows);
        var plan = definition.Compile(ReportOutputs.Pdf);
        Assert.Equal("REPORT_GROUP_HIERARCHY", Assert.Throws<ReportException>(() => plan.Prepare(options).Run()).Code);
    }

    [Fact]
    public void HierarchyGrowingLabelPreservesTheSeparatorGap() {
        var definition = HierarchyReport(text: StandaloneGroupName("Accounts.Label", 0, 3, left: 1450, width: 1300,
            alignment: 1, growth: [.. Dword(1), .. Dword(1), .. Name("Fit to box")]));
        using var rows = definition.CreateDataTable("Records");
        rows.Rows.Add(4, DBNull.Value, DBNull.Value, "Alpha Beta Gamma Delta Epsilon");
        var options = new ReportRunOptions();
        options.SetData("Records", rows);
        var page = Assert.Single(definition.Compile(ReportOutputs.Pdf).Prepare(options).Run().Pages);
        var label = Assert.Single(page.Items.OfType<PlacedReportText>()).Rectangle;
        var line = Assert.Single(page.Items.OfType<PlacedReportRule>()).Rectangle;
        Assert.True(label.Height > 17);
        Assert.Equal(2, line.Top - label.Top - label.Height, 2);
    }

    private static ReportDefinition HierarchyReport(int parent = 1, int indent = 300, OfficeLegacyImportLimits? limits = null,
        byte[]? text = null, bool pictureAsText = false) {
        byte[] bitmap = [
            .. Record(0x00b1, Record(0x00ae, NativeTextGeometry(1200, 300), Dword(0)),
                Reference("Accounts.Photo", 0, 2), Word(1200), Word(300), [0, 0, 0, 1, 0, 1, 0, 0, 0, 1]),
            .. Record(0x00be, Word(0), Word(40)),
            .. Record(0x00fd, Record(0x00fc, Word(1), [0, 6], Word(1), new byte[4], Name(string.Empty), Name(string.Empty),
                Word(0), Name(string.Empty), [0, 0, 0, 0, 0, 0, 0, 1, 0, 6, 0, 0, 0, 0, 0, 0], Dword(1), Dword(1), Name("Fit to box")),
                UnsetTextReferences(14)),
            .. Record(0x00ed, Record(0x00ec, new byte[14], Dword(-1), Dword(20), [1], new byte[11]), UnsetTextReferences(11)),
            .. Record(0x0009, new byte[8], Dword(1000), Dword(1000), new byte[16]),
            .. Record(0x00b2)
        ];
        return ReadGroupCaption(inHeader: true, integerGroup: true, producerMajor: 14, hierarchyIndent: indent,
            limits: limits, hierarchyHeader: [bitmap, .. text is null ? Array.Empty<byte[]>() : new[] { text },
                NativeHorizontalRuleRecord(0, 380, 8600, left: 0)],
            groupRecords: [.. Group(1, parent: ("Accounts.Parent", parent)), .. Record(0x00e6)],
            extraProgram: [.. Field("Parent", CrystalSavedFieldType.Int32), .. Field("Photo", CrystalSavedFieldType.Picture),
                .. text is not null && !pictureAsText ? Field("Label", CrystalSavedFieldType.String) : Array.Empty<byte>()]);
    }
}
