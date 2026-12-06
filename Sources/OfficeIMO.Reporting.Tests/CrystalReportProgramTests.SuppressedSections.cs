using System.Data;
using System.Xml.Linq;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Model;
using OfficeIMO.Reporting.Rdl;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    [Theory]
    [InlineData(false, null)]
    [InlineData(true, null)]
    [InlineData(false, false)]
    [InlineData(false, true)]
    public void NativeSuppressedDetailsLeaveGroupedSummariesAndTypedRows(bool suppressDetailArea, bool? groupFooterAreaVisible) {
        var (definition, _) = ReadSummaryReport(grouped: true, suppressDetailArea, boxEndSection: 3, groupFooterAreaVisible);
        using var rows = new DataTable();
        rows.Columns.Add(GroupField, typeof(string));
        rows.Columns.Add("Accounts.Amount", typeof(decimal));
        rows.Columns.Add("Accounts.Status", typeof(string));
        rows.Rows.Add("A", 12.50m, "Live");
        rows.Rows.Add("B", 8.00m, "Live");
        rows.Rows.Add("A", 10.00m, "Live");
        rows.Rows.Add("Filtered", 100.00m, "Skip");

        var result = definition.Compile(ReportOutputs.Pdf | ReportOutputs.FlowHtml | ReportOutputs.DataXml)
            .Prepare(new ReportRunOptions { Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Records"] = rows } }).Run();
        var page = Assert.Single(result.Pages);
        Assert.Equal(new[] { "Regional register", "A", "B" }, page.Items.OfType<PlacedReportText>().Select(text => text.Value));
        bool hasFooter = groupFooterAreaVisible == true;
        Assert.Equal(new[] { 10d, 30d, hasFooter ? 79d : 50d }, page.Items.OfType<PlacedReportText>().Select(text => text.Rectangle.Top));
        Assert.Equal(2, Assert.Single(result.FlowSections).Body.Count);
        using var data = new MemoryStream();
        result.SaveAsDataXml(data);
        data.Position = 0;
        var table = Assert.Single(XDocument.Load(data).Descendants("Dataset"));
        Assert.Equal(3, table.Element("Rows")!.Elements("Row").Count());
        Assert.Equal(new[] { "22.50", "8.00" }, table.Descendants("Group").Select(g => g.Descendants("Summary").First().Value));

        using var rdl = new MemoryStream();
        RdlReport.Save(definition, rdl, OfficeConversionLossPolicy.Allow);
        var xml = XDocument.Load(rdl);
        var ns = xml.Root!.Name.Namespace;
        Assert.Single(xml.Descendants(ns + "Group"));
        Assert.Equal(hasFooter ? new[] { "20pt", "29pt" } : new[] { "20pt" },
            xml.Descendants(ns + "TablixRow").Elements(ns + "Height").Select(height => height.Value));
        Assert.DoesNotContain(xml.Descendants(ns + "TablixMember"), member =>
            member.Element(ns + "Group") is null && member.Element(ns + "KeepWithGroup") is not null);
    }

    [Fact]
    public void NativeTitleOnlyReportExportsRdlWithoutDetailBands() {
        var (definition, options) = ReadSummaryReport(grouped: false);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(short));
        rows.Columns.Add("Items.Label", typeof(string));
        rows.Rows.Add((short)7, "Hidden detail");
        options.SetData("Records", rows);
        var result = definition.Compile(ReportOutputs.Pdf | ReportOutputs.DataXml).Prepare(options).Run();
        var title = Assert.IsType<PlacedReportText>(Assert.Single(Assert.Single(result.Pages).Items));
        Assert.Equal("Title only", title.Value);
        Assert.Single(result.Tables.Single().Rows.Cast<DataRow>());

        using var rdl = new MemoryStream();
        RdlReport.Save(definition, rdl, OfficeConversionLossPolicy.Allow);
        var xml = XDocument.Load(rdl);
        var ns = xml.Root!.Name.Namespace;
        Assert.Empty(xml.Descendants(ns + "Tablix"));
        Assert.Equal("Title only", Assert.Single(xml.Descendants(ns + "TextRun").Elements(ns + "Value")).Value);
    }

    [Fact]
    public void RdlPackageKeepsContextForABlankChildWithSuppressedDetails() {
        using var source = CreateLinkedParentReport("LanguageCode", childLayout:
            SuppressedSectionLayout(grouped: false, suppressDetailArea: false, boxEndSection: null, blankTitle: true)).Report;
        var (definition, _) = CrystalReportImport.LoadReport(source, [], useSavedData: false, 240);
        var package = RdlWriter.BuildPackage(definition, OfficeConversionLossPolicy.Allow, default);
        using var manifestStream = new MemoryStream(package.Manifest);
        var manifest = Assert.Single(XDocument.Load(manifestStream).Root!.Elements("Subreport"));
        string context = (string)manifest.Attribute("contextDataset")!;
        var part = Assert.Single(package.Reports, entry => entry.File == (string?)manifest.Attribute("file"));
        using var childStream = new MemoryStream(part.Bytes);
        var report = XDocument.Load(childStream);
        var ns = report.Root!.Name.Namespace;
        var body = Assert.Single(report.Descendants(ns + "Body"));
        Assert.Equal("20pt", body.Element(ns + "Height")!.Value);
        var hidden = Assert.Single(body.Descendants(ns + "Textbox"));
        Assert.Equal("true", Assert.Single(hidden.Descendants(ns + "Hidden")).Value);
        Assert.Equal($"=First(Fields!Active.Value, \"{context}\")", Assert.Single(hidden.Descendants(ns + "Value")).Value);
        Assert.Empty(body.Descendants(ns + "Tablix"));
    }

    [Fact]
    public void NativeSuppressedBandRejectsDrawingsAnchoredInAnotherSection() {
        var failure = Assert.Throws<ReportException>(() => ReadSummaryReport(grouped: true, boxEndSection: 4));
        Assert.Equal("CRYSTAL_PRINT_UNSUPPORTED", failure.Code);
        Assert.Contains("In-band drawing section reference", failure.Message);
    }

    private static (ReportDefinition Definition, ReportRunOptions Options) ReadSummaryReport(bool grouped,
        bool suppressDetailArea = false, int? boxEndSection = null, bool? groupFooterAreaVisible = null) {
        byte[] source = grouped ? RankedGroupProgram() : DeclarativeDefinition(extraFormulas:
            Calculated("Title", "'Title only'", CrystalSavedFieldType.String, false, false, [], textBytes: 22));
        byte[] layout = SuppressedSectionLayout(grouped, suppressDetailArea, boxEndSection, groupFooterAreaVisible: groupFooterAreaVisible);
        var limits = new OfficeLegacyImportLimits();
        var fields = CrystalDatabaseField.ReadPushedFields([.. source, .. layout], limits, default);
        var program = CrystalReportProgram.Read([.. source, .. SuppressedSectionChart()], fields, grouped ? 0 : 16, limits, default);
        var definition = CrystalLayoutReader.Read(layout, fields, program, null!, 200, limits, default, subreport: true);
        var options = new ReportRunOptions();
        if (!grouped) options.Parameters.Set("LanguageCode", 11d);
        return (definition, options);
    }

    private static byte[] SuppressedSectionLayout(bool grouped, bool suppressDetailArea, int? boxEndSection, bool blankTitle = false,
        bool? groupFooterAreaVisible = null) {
        string field = grouped ? GroupField : "Items.Label";
        int ordinal = grouped ? 0 : 1;
        var unset = Reference(string.Empty, 0, 0xffff);
        byte[] FieldObject(string name, byte pool, int index) => [
            .. Record(0x009f, NativeTextGeometry(2200, 250), Reference(name, pool, index), new byte[6], Word(index), [pool]),
            .. NativeTextProperties(true, unset, left: 0, top: 0), .. NativeTextFont(),
            .. Record(0x00ea), .. Record(0x00f1, Record(0x00f0, Word(0)), unset), .. Record(0x00f9), .. Record(0x00f9),
            .. Record(0x00ef), .. Record(0x00f3), .. Record(0x00f7), .. Record(0x00f5),
            .. Record(0x00fb, Record(0x00fa, [1], new byte[16], Dword(65536), Dword(0), [0]), UnsetTextReferences(7)),
            .. Record(0x00eb), .. Record(0x00a0)
        ];
        byte[] Format(byte kind, bool header, bool section, bool suppress = false) => Record(0x00ff,
            Record(0x00fe, [kind], Word(header ? 1 : 0), Word(section ? 1 : 0), Word(suppress && section ? 0 : 1),
                Word(suppress && !section ? 0 : 1), new byte[4], Word(section ? 1 : 0), new byte[8], Dword(-1),
                kind == 3 ? [0, 1, 0, 0, 0, 0, 0, 0, 0, 0, 0, 1, .. new byte[14]]
                    : [.. new byte[8], .. Name(string.Empty), .. new byte[11]]), UnsetTextReferences(14));
        byte[] Band(byte kind, bool header, ushort tag, bool suppress, params byte[][] items) => [
            .. Record(tag, Record(0x008c, Dword(tag == 0x0099 && groupFooterAreaVisible.HasValue ? 580 : 400), Word(0), Word(items.Length))), .. Record(0x009d),
            .. Format(kind, header, true, suppress), .. items.SelectMany(item => item), .. Record((ushort)(tag + 1))
        ];
        byte[] Area(byte kind, bool header, bool suppress, params byte[][] bands) => [
            .. Record(0x008a, Dword(0), Word(bands.Length)), .. Record(0x009c),
            .. Format(kind, header, false, suppress), .. bands.SelectMany(band => band), .. Record(0x008b)
        ];
        return [
            .. Record(0x0066, new byte[3], Dword(200), Dword(200), Dword(200), Dword(200)),
            .. Record(0x018e, Dword(9000), Dword(groupFooterAreaVisible.HasValue ? 3000 : 2100), UnsetTextReferences(4), Word(1)),
            .. Record(0x0082), .. Record(0x009b, [2], Word(0)),
            .. Area(2, true, false,
                Band(2, true, 0x008d, true, FieldObject(field, 0, ordinal), SuppressedSectionChart()),
                Band(2, true, 0x008d, false, blankTitle ? [] : [FieldObject("@Title", 1, grouped ? 0 : 7)])),
            .. Area(2, false, false), .. Record(0x0083),
            .. (grouped ? [
                .. Record(0x0088, [0, 0, 0, 0, 0, 0, 0, 0, 57, 81, 7, 0, 0, 0, 0, 0, 0, 0, 0, 1, 0, 0, 255, 255]),
                .. Record(0x009b, [3], Word(0)), .. Area(3, true, false, Band(3, true, 0x0097, false, FieldObject(field, 0, ordinal))),
                .. Area(3, false, groupFooterAreaVisible == false, Band(3, false, 0x0099, groupFooterAreaVisible is null)),
                .. Group(1, topGroupCount: 2), .. Record(0x00e6), .. Record(0x0089)
            ] : Array.Empty<byte>()),
            .. Record(0x0086), .. Record(0x009b, [4], Word(0)),
            .. Area(4, true, suppressDetailArea, Band(4, true, 0x0095, !suppressDetailArea,
                [FieldObject(field, 0, ordinal), .. (boxEndSection is int end ? [GroupSectionBox(1200, end)] : Array.Empty<byte[]>())])),
            .. Area(4, false, false), .. Record(0x0087)
        ];
    }

    private static byte[] SuppressedSectionChart() => [
        .. Record(0x00b4, Record(0x00b3, Record(0x00ae)), new byte[4]),
        .. Record(0x00be), .. Record(0x00fd), .. Record(0x00ed), .. Record(0x0009),
        .. Record(0x0128), .. Record(0x011c, [0, 0, 1, 0, 2]), .. Record(0x011f, new byte[4]), .. Record(0x0120),
        .. Record(0x011d), .. Record(0x0121), .. Record(0x0129), .. Record(0x00b5)
    ];
}
