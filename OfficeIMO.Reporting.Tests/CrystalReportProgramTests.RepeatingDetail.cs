using System.Data;
using System.Globalization;
using System.Xml.Linq;
using OfficeIMO.Core.Internal;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Model;
using OfficeIMO.Reporting.Rdl;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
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
        var options = new ReportRunOptions { Data = { ["Records"] = rows }, Culture = CultureInfo.GetCultureInfo("en-US") };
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
        if (suppressSecondSection) {
            var failure = Assert.Throws<OfficeConversionException>(() => RdlReport.Save(report, rdl, OfficeConversionLossPolicy.Allow));
            Assert.Contains(failure.Report.Diagnostics, item => item.Code == "RDL_EXPORT_CRYSTAL_LAYOUT" &&
                item.Message.Contains("suppression"));
            Assert.Equal(0, rdl.Length);
            return;
        }
        RdlReport.Save(report, rdl, OfficeConversionLossPolicy.Allow);
        var document = XDocument.Load(rdl);
        XNamespace ns = document.Root!.Name.Namespace;
        var rowsHierarchy = Assert.Single(document.Descendants(ns + "TablixRowHierarchy"));
        var detail = Assert.Single(rowsHierarchy.Element(ns + "TablixMembers")!.Elements(ns + "TablixMember"));
        Assert.NotNull(detail.Element(ns + "Group"));
        Assert.Collection(detail.Element(ns + "TablixMembers")!.Elements(ns + "TablixMember"),
            member => Assert.Null(member.Element(ns + "Group")), member => Assert.Null(member.Element(ns + "Group")));
        Assert.Equal(new[] { "25pt", "20pt" }, document.Descendants(ns + "TablixRow")
            .Select(row => (string?)row.Element(ns + "Height")));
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
        var options = new ReportRunOptions { Data = { ["Records"] = rows }, Culture = CultureInfo.GetCultureInfo("en-US") };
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

    private static MemoryStream RepeatingDetailsReport(bool suppressSecondSection, bool recordFooter = false, bool keepDetailsTogether = false) {
        byte[] selectionFlags = new byte[19];
        selectionFlags[2] = selectionFlags[10] = 1;
        byte[] selection = Formula("Record Selection", 1, "{Items.Filter} = \"Use\"",
            dependency: Reference("Items.Filter", 0, 2), flags: selectionFlags);
        byte[] formulas = [
            .. Calculated("Note", "{Items.Label}", CrystalSavedFieldType.String, false, true, [Reference("Items.Label", 0, 1)]),
            .. PrintCondition("Section_Visibility", 22, "{@Note} = 'Second'", [Reference("@Note", 1, 7)], 1, 9)
        ];
        byte[] definition = [.. DeclarativeDefinition(codeType: CrystalSavedFieldType.Number,
                extraFields: Field("Filter", CrystalSavedFieldType.String), extraFormulas: formulas, recordSelection: selection),
            .. Sort("Items.Code", 0, direction: 1),
            .. RecordScopedPageLayout(includeReportFooter: false, includePageHeader: false, pageHeight: recordFooter ? 1700 : 1800,
                pageFooterName: recordFooter ? "@Note" : null, pageFooterIndex: 7, conditionalDetail: recordFooter,
                secondDetail: ("Items.Code", 0, 0, 400, suppressSecondSection), keepDetailsTogether: keepDetailsTogether)];
        return new MemoryStream(OfficeCompoundFileWriter.Write([
            new OfficeCompoundStream("Contents", DefinitionStream(definition)), new OfficeCompoundStream("PromptManager", new byte[16])
        ]));
    }
}
