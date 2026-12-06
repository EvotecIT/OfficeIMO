using System.Data;
using System.Globalization;
using System.Xml.Linq;
using OfficeIMO.Core.Internal;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Model;
using OfficeIMO.Reporting.Rdl;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    private const string CompoundDetailVisibility = "{Items.Label} = 'Second' OR ({Items.Label} = 'Separate' AND {Items.Tail} = 'Stop')";

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void NativeDetailSectionsRepeatTogetherForEachSelectedAndSortedRecord(bool suppressSecondSection) {
        using var source = RepeatingDetailsReport(suppressSecondSection);
        var (report, _) = CrystalReportImport.LoadReport(source, [], useSavedData: false, 360);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(double));
        rows.Columns.Add("Items.Label", typeof(string));
        rows.Columns.Add("Items.Filter", typeof(string));
        rows.Rows.Add(10d, "First", "Use");
        rows.Rows.Add(99d, "Excluded", "Skip");
        rows.Rows.Add(5d, "Third", "Use");
        rows.Rows.Add(20d, "Second", "Use");
        var options = new ReportRunOptions { Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Records"] = rows }, Culture = CultureInfo.GetCultureInfo("en-US") };
        options.Parameters.Set("LanguageCode", 11d);
        var prepared = report.Compile(ReportOutputs.Pdf | ReportOutputs.FlowHtml).Prepare(options);
        string[] firstPage = suppressSecondSection ? ["Second", "First", "10.00"] : ["Second", "20.00", "First"];
        string[] secondPage = suppressSecondSection ? ["Third", "5.00"] : ["10.00", "Third", "5.00"];
        foreach (var output in new[] { prepared.Run(), prepared.Run() }) {
            Assert.Collection(output.Pages,
                page => Assert.Equal(firstPage, page.Items.OfType<PlacedReportText>().Select(item => item.Value)),
                page => Assert.Equal(secondPage, page.Items.OfType<PlacedReportText>().Select(item => item.Value)));
            Assert.Equal(firstPage.Concat(secondPage), Assert.Single(output.FlowSections).Body
                .SelectMany(band => band.Items.OfType<PlacedReportText>()).Select(item => item.Value));
        }

        using var rdl = new MemoryStream();
        RdlReport.Save(report, rdl, OfficeConversionLossPolicy.Allow);
        var document = XDocument.Load(rdl);
        XNamespace ns = document.Root!.Name.Namespace;
        var rowsHierarchy = Assert.Single(document.Descendants(ns + "TablixRowHierarchy"));
        var detail = Assert.Single(rowsHierarchy.Element(ns + "TablixMembers")!.Elements(ns + "TablixMember"));
        Assert.NotNull(detail.Element(ns + "Group"));
        var members = detail.Element(ns + "TablixMembers")!.Elements(ns + "TablixMember").ToArray();
        Assert.All(members, member => Assert.Null(member.Element(ns + "Group")));
        Assert.Equal(2, members.Length);
        Assert.Null(members[0].Element(ns + "Visibility"));
        var hidden = members[1].Element(ns + "Visibility")?.Element(ns + "Hidden");
        if (suppressSecondSection) {
            Assert.NotNull(hidden);
            Assert.Contains("CompareOrdinal(CStr(Fields!Items_Label.Value), CStr(\"Second\"))", hidden.Value);
        } else {
            Assert.Null(hidden);
        }
        Assert.Equal(new[] { "25pt", "20pt" }, document.Descendants(ns + "TablixRow")
            .Select(row => (string?)row.Element(ns + "Height")));
    }

    [Fact]
    public void RdlReportsThePageRecordDifferenceWhenCrystalDetailsAreSuppressed() {
        using var source = RepeatingDetailsReport(suppressSecondSection: false, singlePageRecord: true);
        var (definition, _) = CrystalReportImport.LoadReport(source, [], useSavedData: false, 360);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(double));
        rows.Columns.Add("Items.Label", typeof(string));
        rows.Columns.Add("Items.Filter", typeof(string));
        rows.Rows.Add(100d, "Second", "Use");
        rows.Rows.Add(90d, "Visible A", "Use");
        rows.Rows.Add(80d, DBNull.Value, "Use");
        rows.Rows.Add(70d, "Visible B", "Use");
        rows.Rows.Add(60d, "Visible C", "Use");
        rows.Rows.Add(50d, "Second", "Use");
        var options = new ReportRunOptions { Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Records"] = rows } };
        options.Parameters.Set("LanguageCode", 11d);
        var native = definition.Compile(ReportOutputs.Pdf).Prepare(options).Run();
        Assert.Collection(native.Pages,
            page => Assert.Equal(new[] { "Second", "Visible A", "Visible B", "Visible B" }, Text(page)),
            page => Assert.Equal(new[] { "Visible C", "Visible C", "Second" }, Text(page)));

        using var output = new MemoryStream();
        var report = RdlReport.Save(definition, output, OfficeConversionLossPolicy.Allow);
        Assert.Single(report.Diagnostics, item => item.Code == "RDL_EXPORT_CRYSTAL_PAGE_RECORD_SUPPRESSION" &&
            item.LossKind == OfficeConversionLossKind.Omission);
        var xml = XDocument.Load(output);
        XNamespace ns = xml.Root!.Name.Namespace;
        var member = Assert.Single(xml.Descendants(ns + "TablixRowHierarchy").Descendants(ns + "TablixMember"));
        Assert.Contains("If(IsNothing(Fields!Items_Label.Value), True,", member.Element(ns + "Visibility")!.Element(ns + "Hidden")!.Value);
        var row = Assert.Single(xml.Descendants(ns + "TablixRow"));
        var carrier = Assert.Single(row.Descendants(ns + "Textbox"), box => box.Element(ns + "Visibility") is not null);
        string reference = $"ReportItems!{(string?)carrier.Attribute("Name")}.Value";
        Assert.Equal($"=First({reference})", Assert.Single(xml.Descendants(ns + "PageHeader").Descendants(ns + "Value")).Value);
        Assert.Equal($"=Last({reference})", Assert.Single(xml.Descendants(ns + "PageFooter").Descendants(ns + "Value")).Value);

        static IEnumerable<string> Text(ReportPage page) => page.Items.OfType<PlacedReportText>().Select(item => item.Value);
    }

    [Theory]
    [InlineData(false, false, false)]
    [InlineData(true, false, false)]
    [InlineData(true, true, false)]
    [InlineData(true, true, true)]
    public void RdlPageRecordFieldsFollowTheParentAcrossRepeatedDetailBands(bool conditionalSecondSection,
        bool conditionalFirstSection, bool neverSuppress) {
        using var source = RepeatingDetailsReport(conditionalSecondSection, recordFooter: conditionalFirstSection,
            multiplePageRecords: true, neverSuppress: neverSuppress);
        var (definition, _) = CrystalReportImport.LoadReport(source, [], useSavedData: false, 360);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(double));
        rows.Columns.Add("Items.Label", typeof(string));
        rows.Columns.Add("Items.Filter", typeof(string));
        rows.Columns.Add("Items.Tail", typeof(string));
        rows.Rows.Add(10d, "First", "Use", "West");
        rows.Rows.Add(5d, "Third", "Use", "North");
        rows.Rows.Add(20d, "Second", "Use", "South");
        var options = new ReportRunOptions { Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Records"] = rows } };
        options.Parameters.Set("LanguageCode", 11d);
        var native = definition.Compile(ReportOutputs.Pdf).Prepare(options).Run();
        bool suppressSecondSection = conditionalSecondSection && !neverSuppress;
        bool suppressWholeRecords = conditionalFirstSection && suppressSecondSection;
        string[] firstPage = suppressWholeRecords ? ["Second", "First", "10.00", "Third", "North"]
            : suppressSecondSection ? ["Second", "Second", "First", "10.00", "West"]
            : ["Second", "Second", "20.00", "First", "West"];
        string[] secondPage = suppressWholeRecords ? ["Third", "5.00", "North"]
            : suppressSecondSection ? ["Third", "Third", "5.00", "North"]
            : ["First", "10.00", "Third", "5.00", "North"];
        Assert.Collection(native.Pages,
            page => Assert.Equal(firstPage, Text(page)), page => Assert.Equal(secondPage, Text(page)));

        using var output = new MemoryStream();
        var conversion = RdlReport.Save(definition, output, OfficeConversionLossPolicy.Allow);
        Assert.Equal(suppressWholeRecords, conversion.Diagnostics.Any(item =>
            item.Code == "RDL_EXPORT_CRYSTAL_PAGE_RECORD_SUPPRESSION" && item.LossKind == OfficeConversionLossKind.Omission));
        var xml = XDocument.Load(output);
        XNamespace ns = xml.Root!.Name.Namespace;
        var hierarchy = Assert.Single(xml.Descendants(ns + "TablixRowHierarchy"));
        var carriers = hierarchy.Descendants(ns + "TablixHeader").ToArray();
        Assert.Equal(2, carriers.Length);
        Assert.All(carriers, header => Assert.Equal("0pt", header.Element(ns + "Size")!.Value));
        var labels = SourceName("=Fields!Items_Label.Value");
        var tails = SourceName("=Fields!Items_Tail.Value");
        Assert.DoesNotContain(xml.Descendants(ns + "TablixRows").Descendants(ns + "Textbox"),
            box => (string?)box.Attribute("Name") == labels || (string?)box.Attribute("Name") == tails);
        Assert.Equal($"=First(ReportItems!{labels}.Value)",
            Assert.Single(xml.Descendants(ns + "PageHeader").Descendants(ns + "Value")).Value);
        Assert.Equal($"=Last(ReportItems!{tails}.Value)",
            Assert.Single(xml.Descendants(ns + "PageFooter").Descendants(ns + "Value")).Value);

        string SourceName(string expected) {
            var sourceBox = Assert.Single(carriers.Select(header =>
                Assert.Single(header.Element(ns + "CellContents")!.Elements(ns + "Textbox"))),
                box => Assert.Single(box.Descendants(ns + "Value")).Value == expected);
            Assert.Equal("true", sourceBox.Element(ns + "Visibility")!.Element(ns + "Hidden")!.Value);
            return (string)sourceBox.Attribute("Name")!;
        }

        static IEnumerable<string> Text(ReportPage page) => page.Items.OfType<PlacedReportText>().Select(item => item.Value);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void RdlRetainsFixedPageHeaderSpaceWhenTheFirstRecordHidesASection(bool memoAlias) {
        using var source = RepeatingDetailsReport(suppressSecondSection: false, multiplePageRecords: true,
            conditionalPageHeader: true, memoAlias: memoAlias);
        var (definition, _) = CrystalReportImport.LoadReport(source, [], useSavedData: false, 360);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(double));
        rows.Columns.Add("Items.Label", typeof(string));
        rows.Columns.Add("Items.Filter", typeof(string));
        rows.Columns.Add("Items.Tail", typeof(string));
        rows.Rows.Add(50d, "First", "Use", "Hide");
        rows.Rows.Add(40d, "Second", "Use", "Show");
        rows.Rows.Add(30d, "Third", "Use", DBNull.Value);
        rows.Rows.Add(20d, "Fourth", "Use", "Show");
        rows.Rows.Add(10d, "Fifth", "Use", "Show");
        var options = new ReportRunOptions { Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Records"] = rows } };
        options.Parameters.Set("LanguageCode", 11d);
        var native = definition.Compile(ReportOutputs.Pdf).Prepare(options).Run();
        Assert.Collection(native.Pages,
            page => Assert.Equal(("First", 10d), Text(page).First()),
            page => Assert.Equal(("Third", 10d), Text(page).First()),
            page => Assert.Equal(new[] { ("Fifth", 10d), ("Fifth", 30d) }, Text(page).Take(2)));

        const string lossCode = "RDL_EXPORT_CRYSTAL_PAGE_SECTION_HEIGHT";
        using var rdl = new MemoryStream();
        var converted = RdlReport.Save(definition, rdl, OfficeConversionLossPolicy.Allow);
        Assert.Single(converted.Diagnostics, item => item.Code == lossCode && item.LossKind == OfficeConversionLossKind.Omission);
        var xml = XDocument.Load(rdl);
        XNamespace ns = xml.Root!.Name.Namespace;
        var header = Assert.Single(xml.Descendants(ns + "PageHeader"));
        Assert.Equal("20pt", header.Element(ns + "Height")!.Value);
        var section = Assert.Single(header.Element(ns + "ReportItems")!.Elements(ns + "Rectangle"));
        Assert.Single(section.Element(ns + "ReportItems")!.Elements(ns + "Textbox"));
        Assert.Equal("20pt", section.Element(ns + "Height")!.Value);
        var sourceBox = Assert.Single(xml.Descendants(ns + "TablixHeader").Descendants(ns + "Textbox"),
            box => Assert.Single(box.Descendants(ns + "Value")).Value == "=Fields!Items_Tail.Value");
        string sourceName = (string)sourceBox.Attribute("Name")!;
        string hidden = section.Element(ns + "Visibility")!.Element(ns + "Hidden")!.Value;
        Assert.Contains("If(IsNothing(recordValue), True,", hidden);
        Assert.Contains($")(First(ReportItems!{sourceName}.Value))", hidden);
        Assert.Single(hidden.Split(new[] { "ReportItems!" }, StringSplitOptions.None).Skip(1));

        string destination = Path.GetTempFileName();
        try {
            File.WriteAllText(destination, "existing");
            var failure = Assert.Throws<OfficeConversionException>(() => RdlReport.Save(definition, destination));
            Assert.Contains(failure.Report.Diagnostics, item => item.Code == lossCode);
            Assert.Equal("existing", File.ReadAllText(destination));
        } finally {
            File.Delete(destination);
        }

        static IEnumerable<(string, double)> Text(ReportPage page) => page.Items.OfType<PlacedReportText>()
            .Select(item => (item.Value, item.Rectangle.Top));
    }

    [Fact]
    public void RdlDetailSectionVisibilityPreservesCrystalShortCircuitAndNullFallback() {
        using var source = RepeatingDetailsReport(suppressSecondSection: true, compoundDetail: CompoundDetailVisibility);
        var (definition, _) = CrystalReportImport.LoadReport(source, [], useSavedData: false, 360);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(double));
        rows.Columns.Add("Items.Label", typeof(string));
        rows.Columns.Add("Items.Filter", typeof(string));
        rows.Columns.Add("Items.Tail", typeof(string));
        rows.Rows.Add(100d, "Second", "Use", DBNull.Value);
        rows.Rows.Add(90d, "Visible A", "Use", DBNull.Value);
        rows.Rows.Add(80d, DBNull.Value, "Use", "Stop");
        rows.Rows.Add(70d, "Separate", "Use", "Stop");
        rows.Rows.Add(60d, "Separate", "Use", "Pass");
        rows.Rows.Add(50d, "Separate", "Use", DBNull.Value);
        var options = new ReportRunOptions { Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Records"] = rows }, Culture = CultureInfo.GetCultureInfo("en-US") };
        options.Parameters.Set("LanguageCode", 11d);
        var native = definition.Compile(ReportOutputs.Pdf).Prepare(options).Run();
        Assert.Equal(new[] { "90.00", "60.00" }, native.Pages.SelectMany(page => page.Items.OfType<PlacedReportText>())
            .Select(item => item.Value).Where(value => value.EndsWith(".00", StringComparison.Ordinal)));

        using var output = new MemoryStream();
        RdlReport.Save(definition, output, OfficeConversionLossPolicy.Allow);
        var xml = XDocument.Load(output);
        XNamespace ns = xml.Root!.Name.Namespace;
        var hidden = Assert.Single(xml.Descendants(ns + "TablixMember").Elements(ns + "Visibility").Elements(ns + "Hidden")).Value;
        Assert.Contains("Fields!Items_Label.Value", hidden);
        Assert.Contains("Fields!Items_Tail.Value", hidden);
    }

    [Fact]
    public void RdlRejectsOversizedCrystalSectionVisibilityBeforeReplacingOutput() {
        string literal = new('"', 33_000);
        using var source = RepeatingDetailsReport(suppressSecondSection: true,
            compoundDetail: $"{{Items.Label}} = '{literal}' OR {{Items.Tail}} = 'Stop'");
        var (definition, _) = CrystalReportImport.LoadReport(source, [], useSavedData: false, 360);
        string destination = Path.GetTempFileName();
        try {
            File.WriteAllText(destination, "existing");
            var failure = Assert.Throws<OfficeConversionException>(() => RdlReport.Save(definition, destination, OfficeConversionLossPolicy.Allow));
            Assert.Contains(failure.Report.Diagnostics, item => item.Code == "RDL_EXPORT_LIMIT");
            Assert.Equal("existing", File.ReadAllText(destination));
        } finally {
            File.Delete(destination);
        }
    }

    [Fact]
    public void SuppressedDetailDoesNotSupplyThePreviousPagesLastRecord() {
        using var source = RepeatingDetailsReport(suppressSecondSection: false, recordFooter: true);
        var (report, _) = CrystalReportImport.LoadReport(source, [], useSavedData: false, 360);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(double));
        rows.Columns.Add("Items.Label", typeof(string));
        rows.Columns.Add("Items.Filter", typeof(string));
        rows.Rows.Add(10d, "Second", "Use");
        rows.Rows.Add(20d, "First", "Use");
        var options = new ReportRunOptions { Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Records"] = rows }, Culture = CultureInfo.GetCultureInfo("en-US") };
        options.Parameters.Set("LanguageCode", 11d);
        var output = report.Compile(ReportOutputs.Pdf).Prepare(options).Run();

        Assert.Collection(output.Pages,
            first => Assert.Equal(new[] { "First", "20.00", "First" }, first.Items.OfType<PlacedReportText>().Select(item => item.Value)),
            second => Assert.Equal(new[] { "10.00", "Second" }, second.Items.OfType<PlacedReportText>().Select(item => item.Value)));
    }

    [Fact]
    public void MultipleDetailSectionsDiagnoseUnqualifiedKeepTogether() {
        using var source = RepeatingDetailsReport(suppressSecondSection: false, keepDetailsTogether: true);
        var (report, _) = CrystalReportImport.LoadReport(source, [], useSavedData: false, 360);
        var failure = Assert.Throws<ReportException>(() => report.Compile(ReportOutputs.Pdf));
        Assert.Equal("CRYSTAL_PRINT_UNSUPPORTED", failure.Code);
        Assert.Contains("Keep Together across repeating detail sections", failure.Message);
        Assert.Equal(ReportOutputs.TabularXlsx, report.Compile(ReportOutputs.TabularXlsx).Outputs);
    }

    private static MemoryStream RepeatingDetailsReport(bool suppressSecondSection, bool recordFooter = false,
        bool keepDetailsTogether = false, bool singlePageRecord = false, bool multiplePageRecords = false, bool neverSuppress = false,
        bool conditionalPageHeader = false, bool memoAlias = false, string? compoundDetail = null) {
        byte[] selectionFlags = new byte[19];
        selectionFlags[2] = selectionFlags[10] = 1;
        byte[] selection = Formula("Record Selection", 1, "{Items.Filter} = \"Use\"",
            dependency: Reference("Items.Filter", 0, 2), flags: selectionFlags);
        byte[] formulas = [
            .. Calculated("Note", "{Items.Label}", CrystalSavedFieldType.String, false, true, [Reference("Items.Label", 0, 1)]),
            .. (memoAlias ? PrintCondition("Section_Visibility", 22, "{@Tail} = 'Hide'", [Reference("@Tail", 1, 9)], 1, 9)
                : compoundDetail is not null ? PrintCondition("Section_Visibility", 22, compoundDetail,
                    [Reference("Items.Label", 0, 1), Reference("Items.Tail", 0, 3)], 1)
                : conditionalPageHeader ? PrintCondition("Section_Visibility", 22, "{Items.Tail} = 'Hide'",
                    [Reference("Items.Tail", 0, 3)], 1)
                : neverSuppress ? PrintCondition("Section_Visibility", 22, "False", [])
                : PrintCondition("Section_Visibility", 22, "{@Note} = 'Second'", [Reference("@Note", 1, 7)], 1, 9)),
            .. (multiplePageRecords ? Calculated("Tail", "{Items.Tail}", CrystalSavedFieldType.String, false, true,
                [Reference("Items.Tail", 0, 3)]) : [])
        ];
        byte[] definition = [.. DeclarativeDefinition(codeType: CrystalSavedFieldType.Number,
                extraFields: [.. Field("Filter", CrystalSavedFieldType.String),
                    .. (multiplePageRecords || compoundDetail is not null ? Field("Tail", memoAlias ? CrystalSavedFieldType.Memo : CrystalSavedFieldType.String) : [])],
                extraFormulas: formulas, recordSelection: selection),
            .. Sort("Items.Code", 0, direction: 1),
            .. RecordScopedPageLayout(headerName: "@Note", headerIndex: 7, includeReportFooter: false,
                includePageHeader: singlePageRecord || multiplePageRecords, conditionalPageHeader: conditionalPageHeader,
                pageHeight: singlePageRecord || multiplePageRecords ? 2600 : recordFooter ? 1700 : 1800,
                pageFooterName: multiplePageRecords ? "@Tail" : recordFooter || singlePageRecord ? "@Note" : null,
                pageFooterIndex: multiplePageRecords ? 9 : 7,
                conditionalDetail: recordFooter || singlePageRecord,
                secondDetail: singlePageRecord ? null : ("Items.Code", 0, 0, 400, suppressSecondSection),
                keepDetailsTogether: keepDetailsTogether)];
        return new MemoryStream(OfficeCompoundFileWriter.Write([
            new OfficeCompoundStream("Contents", DefinitionStream(definition)), new OfficeCompoundStream("PromptManager", new byte[16])
        ]));
    }
}
