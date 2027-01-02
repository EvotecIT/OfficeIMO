using System.Data;
using OfficeIMO.Core.Internal;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Model;
using OfficeIMO.Reporting.Pdf;
using PdfDocument = OfficeIMO.Pdf.PdfDocument;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    [Theory]
    [InlineData(false, false)]
    [InlineData(true, false)]
    [InlineData(true, true)]
    public void LinkedDetailSubreportUsesTheEvaluatedRowAndRunsOncePerPreparedPlacement(bool horizontalRules, bool onDemand) {
        using var source = PositionedDetailReport(horizontalRules, onDemand);
        var definition = CrystalReport.Load(source, new CrystalReportLoadOptions { ExpandOnDemandSubreports = onDemand });
        using var parent = new DataTable();
        parent.Columns.Add("Items.Code", typeof(int));
        parent.Columns.Add("Items.Label", typeof(string));
        parent.Columns.Add("Lines.LineNum", typeof(int));
        parent.Columns.Add("Items.Filter", typeof(string));
        parent.Rows.Add(1, "First parent", 9, "Use");
        parent.Rows.Add(DBNull.Value, "Hidden child", 11, "Use");
        parent.Rows.Add(2, "Second parent", 11, "Use");
        parent.Rows.Add(99, "Excluded parent", 9, "Skip");
        using var firstChild = DetailChildRows("First child");
        using var secondChild = DetailChildRows("Second child A", "Second child B");
        var requests = new List<(int? Index, double Language)>();
        var options = new ReportData { Tables = { ["Records"] = parent } };
        options.Parameters.Set("LanguageCode", 9d);
        options.SubreportResolver = (request, _) => {
            double language = (double)request.Parameters["LanguageCode"];
            requests.Add((request.DetailRowIndex, language));
            return language == 9d ? firstChild : secondChild;
        };
        if (onDemand) {
            source.Position = 0;
            var inactive = CrystalReport.Load(source);
            var refusal = Assert.Throws<ReportException>(() => inactive.Compile(ReportOutputs.Pdf));
            Assert.Equal("CRYSTAL_PRINT_UNSUPPORTED", refusal.Code);
            var parents = definition.Compile(ReportOutputs.ExcelData).Prepare(options).Run();
            Assert.Equal(3, Assert.Single(parents.Tables).Rows.Count);
            Assert.Empty(requests);
        }
        var plan = definition.Compile(ReportOutputs.Pdf | ReportOutputs.HtmlResponsive | ReportOutputs.ExcelData);
        var prepared = plan.Prepare(options);
        Assert.Equal(new[] { ((int?)0, 11d), ((int?)1, 9d) }, requests);
        parent.Rows[0]["Lines.LineNum"] = DBNull.Value;
        var invalid = Assert.Throws<ReportException>(() => plan.Prepare(options));
        Assert.Equal("REPORT_PARAMETER_TYPE", invalid.Code);
        Assert.Equal("LanguageCode", invalid.Location);
        Assert.Equal(2, requests.Count);
        options.SubreportResolver = (_, _) => throw new InvalidOperationException("Run must use the prepared child.");
        parent.Rows.Clear();
        secondChild.Rows.Clear();
        foreach (var result in new[] { prepared.Run(), prepared.Run() }) {
            Assert.Collection(result.Pages,
                first => Assert.Equal(new[] { "Second parent", "Second child A", "Second child B" }, Text(first)),
                second => Assert.Equal(new[] { "First parent", "First child", "Hidden child" }, Text(second)));
            Assert.Equal(new[] { "Second parent", "Second child A", "Second child B", "First parent", "First child", "Hidden child" },
                Assert.Single(result.FlowSections).Body.SelectMany(band => band.Items.OfType<PlacedReportText>()).Select(item => item.Value));
            Assert.Equal(new object[] { 2, 1, DBNull.Value }, Assert.Single(result.Tables).Rows.Cast<DataRow>().Select(row => row["Items.Code"]));
            var rules = result.Pages.Select(page => page.Items.OfType<PlacedReportRule>().ToArray()).ToArray();
            var flowRules = Assert.Single(result.FlowSections).Body.SelectMany(band => band.Items.OfType<PlacedReportRule>()).ToArray();
            if (horizontalRules) {
                Assert.Collection(rules, page => Assert.Equal(2, page.Length), page => Assert.Equal(2, page.Length));
                Assert.All(rules.SelectMany(page => page), rule => {
                    Assert.Equal(0xc0c0c0, rule.StrokeRgb);
                    Assert.Equal(275, rule.Rectangle.Width);
                    Assert.Equal(0.5, rule.Thickness);
                });
                double expandedDistance = rules[0][1].Rectangle.Top - rules[0][0].Rectangle.Top;
                double singleDistance = rules[1][1].Rectangle.Top - rules[1][0].Rectangle.Top;
                Assert.Equal(24.5, singleDistance, 3);
                Assert.Equal(49.5, expandedDistance, 3);
                Assert.Equal(4, flowRules.Length);
                Assert.Equal(expandedDistance, flowRules[1].Rectangle.Top - flowRules[0].Rectangle.Top, 3);
                Assert.Equal(singleDistance, flowRules[3].Rectangle.Top - flowRules[2].Rectangle.Top, 3);
            } else {
                Assert.All(rules, page => Assert.Empty(page));
                Assert.Empty(flowRules);
            }
        }
        Assert.Equal(2, requests.Count);
        using var pdf = new MemoryStream();
        prepared.Run().SaveAsPdf(pdf);
        pdf.Position = 0;
        using var rendered = PdfDocument.Load(pdf);
        Assert.Contains("Second child B", rendered.ExtractText());

        static IEnumerable<string> Text(ReportPage page) => page.Items.OfType<PlacedReportText>().Select(item => item.Value);
    }

    [Theory]
    [InlineData(2, 1)]
    [InlineData(8, 3)]
    public void DirectDetailSectionsPlaceWholeChildRowsWithoutAddingAParentCaption(int count, int pages) {
        using var source = PositionedDetailReport(horizontalRules: false, direct: true);
        var report = CrystalReport.Load(source);
        using var parent = report.CreateDataTable("Records");
        parent.Rows.Add(1, "Parent", 9, "Use");
        string[] labels = Enumerable.Range(1, count).Select(i => "Child " + i).ToArray();
        using var child = DetailChildRows(labels);
        var data = new ReportData {
            Tables = { ["Records"] = parent },
            SubreportResolver = (request, _) => {
                Assert.Equal(0, request.DetailRowIndex);
                Assert.Equal(9d, request.Parameters["LanguageCode"]);
                return child;
            }
        };
        data.Parameters.Set("LanguageCode", 9d);

        var result = report.Compile(ReportOutputs.Pdf | ReportOutputs.ExcelData, OfficeLossPolicy.Fail).Prepare(data).Run();
        Assert.Equal(pages, result.Pages.Count);
        for (int i = 0; i < pages; i++) {
            var captions = result.Pages[i].Items.OfType<PlacedReportText>().ToArray();
            Assert.Equal(labels.Skip(i * 3).Take(3), captions.Select(item => item.Value));
            Assert.Equal(i == 0 ? 13 : 10, captions[0].Rectangle.Top);
        }
        Assert.Equal("Parent", Assert.Single(result.Tables).Rows[0]["Items.Label"]);
    }

    private static MemoryStream PositionedDetailReport(bool horizontalRules, bool onDemand = false, bool direct = false) {
        byte[] flags = new byte[19];
        flags[2] = flags[10] = 1;
        byte[] selection = Formula("Record Selection", 1, "{Items.Filter} = \"Use\"",
            dependency: Reference("Items.Filter", 0, 3), flags: flags);
        byte[] childSection = [
            .. Record(0x0095, Record(0x008c, Dword(400), Word(0), Word(1), Name("DetailSerials"))),
            .. (direct ? [] : Record(0x009d)), .. LinkedDetailSectionFormat(),
            .. LinkedObject("Serials", 1, 0, Reference("Lines.LineNum", 0, 2), detail: true, placement: (5500, 0),
                horizontalRules: horizontalRules, onDemand: onDemand),
            .. Record(0x0096)
        ];
        byte[] layout = direct ? [
            .. Record(0x0066, new byte[3], Dword(200), Dword(200), Dword(200), Dword(200)),
            .. Record(0x018e, Dword(9000), Dword(2200), FooterUnsetReferences(4), Word(1)),
            .. Record(0x0086), .. LinkedDetailAreaFormat(), .. childSection, .. Record(0x0087)
        ] : RecordScopedPageLayout(includeReportFooter: false, includePageHeader: false, pageHeight: 2200,
            linkedDetail: (LinkedDetailAreaFormat(), childSection));
        byte[] parent = [.. DeclarativeDefinition(codeType: CrystalSavedFieldType.Int32,
                extraFields: [.. Field("LineNum", CrystalSavedFieldType.Int32), .. Field("Filter", CrystalSavedFieldType.String)],
                extraFormulas: FooterVisibilityFormula("Code", 0, "Items"), recordSelection: selection),
            .. Sort("Items.Code", 0, direction: 1), .. layout];
        byte[] child = [.. Record(0x0064, Word(12), new byte[5], Name("Serial detail")),
            .. DeclarativeDefinition(codeType: CrystalSavedFieldType.Int32),
            .. RecordScopedPageLayout(includeReportFooter: false, includePageHeader: false)];
        return new MemoryStream(OfficeCompoundFileWriter.Write([
            new OfficeCompoundStream("Contents", DefinitionStream(parent)),
            new OfficeCompoundStream("PromptManager", new byte[16]),
            new OfficeCompoundStream("Subdocument 1/Contents", DefinitionStream(child)),
            new OfficeCompoundStream("Subdocument 1/PromptManager", new byte[16])
        ]));
    }

    private static DataTable DetailChildRows(params string[] labels) {
        var table = new DataTable();
        table.Columns.Add("Code", typeof(int));
        table.Columns.Add("Label", typeof(string));
        foreach (var label in labels) table.Rows.Add(table.Rows.Count, label);
        return table;
    }
}
