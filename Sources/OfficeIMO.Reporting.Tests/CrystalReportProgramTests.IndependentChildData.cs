using System.Data;
using System.Globalization;
using System.Text;
using System.Xml.Linq;
using OfficeIMO.Core.Internal;
using OfficeIMO.Legacy;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Model;
using OfficeIMO.Reporting.Pdf;
using OfficeIMO.Reporting.Rdl;
using PdfDocument = OfficeIMO.Pdf.PdfDocument;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    // Two one-column batches authored with the synthetic zero key. They deliberately occupy identical stream slots.
    private const string IndependentChildBatch = "p40ljH7YYkn7171o2duNR3wMt2dPtMUY9Yn/";
    private const string IndependentParentBatch = "p40ljH7YYkn7171o2duNR8YMt2dMtMUagYhY";

    [Theory]
    [InlineData(false, null)]
    [InlineData(true, null)]
    [InlineData(false, 2)]
    public void IndependentNativeChildReadsItsOwnSavedRecordsOrUsesApplicationRows(bool onDemand, int? legacyMinor) {
        using var source = IndependentChildContainer(onDemand, includeSavedChild: true, out _, includeUnrelatedPlacement: true,
            legacyChildMinor: legacyMinor);
        byte[] key = new byte[16];
        var (definition, saved) = CrystalReport.LoadIndependentChildReport(source, key, 1, true, 240);
        using var owned = Assert.IsType<DataTable>(saved);
        Assert.Equal(typeof(short), owned.Columns["Items.Code"]!.DataType);
        var plan = definition.Compile(ReportOutputs.Xml);
        Assert.Equal(new short[] { 7, -12 }, Values(plan, owned));

        source.Position = 0;
        var pushed = CrystalReport.LoadIndependentChildReport(source, key, 1, false, 240);
        Assert.Null(pushed.SavedData);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(short));
        rows.Rows.Add((short)31);
        rows.Rows.Add((short)42);
        Assert.Equal(new short[] { 42, 31 }, Values(pushed.Definition.Compile(ReportOutputs.Xml), rows));

        static short[] Values(ReportPlan plan, DataTable data) =>
            plan.Prepare(new ReportData { Tables = { ["Records"] = data } }).Run().Tables.Single().Rows.Cast<DataRow>()
                .Select(row => Assert.IsType<short>(row["Items.Code"])).ToArray();
    }

    [Fact]
    public void IndependentNativeChildRejectsAnUnqualifiedCrystalTenHeader() {
        using var source = IndependentChildContainer(onDemand: false, includeSavedChild: true, out _, legacyChildMinor: 3);
        var failure = Assert.Throws<ReportException>(() => CrystalReport.LoadIndependentChildReport(source, new byte[16], 1, true, 240));
        Assert.Equal("CRYSTAL_SUBREPORT_UNSUPPORTED", failure.Code);
        Assert.Contains("Subreport header", failure.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void IndependentNativeChildCannotUseTheParentCacheOrAnUnreferencedStorage() {
        using var source = IndependentChildContainer(onDemand: false, includeSavedChild: false, out _);
        byte[] key = new byte[16];
        var missing = Assert.Throws<ReportException>(() => CrystalReport.LoadIndependentChildReport(source, key, 1, true, 240));
        Assert.Equal("CRYSTAL_SAVED_DATA_MISSING", missing.Code);
        Assert.Equal("Subdocument 1/DataSourceManager", missing.Location);

        source.Position = 0;
        var unreferenced = Assert.Throws<ReportException>(() => CrystalReport.LoadIndependentChildReport(source, key, 12, true, 240));
        Assert.Equal("CRYSTAL_SUBREPORT_MISSING", unreferenced.Code);
        Assert.Equal("Subdocument 12/Contents", unreferenced.Location);
    }

    [Fact]
    public void IndependentNativeChildCatalogSharesTheParentDefinitionByteBudget() {
        using var source = IndependentChildContainer(onDemand: false, includeSavedChild: true, out int definitionBytes);
        var limits = new LegacyImportLimits { MaxResourceBytes = definitionBytes + 1 };
        var failure = Assert.Throws<OfficeLimitExceededException>(() =>
            CrystalReport.LoadIndependentChildReport(source, new byte[16], 1, true, 240, limits));
        Assert.Equal("crystal-subreport-definition", failure.Owner);
        Assert.Equal(nameof(LegacyImportLimits.MaxResourceBytes), failure.LimitName);
    }

    [Fact]
    public void IndependentNativeChildCannotBypassAnAuthoredParentLink() {
        using var source = LinkedParentReport("LanguageCode");
        var failure = Assert.Throws<ReportException>(() => CrystalReport.LoadIndependentChildReport(source, [], 1, false, 240));
        Assert.Equal("CRYSTAL_SUBREPORT_UNSUPPORTED", failure.Code);
        Assert.Contains("requires a linked parent invocation", failure.Message);
    }

    [Theory]
    [InlineData("Subdocument 1")]
    [InlineData("subdocument 1")]
    public void IndependentNativeChildRejectsDuplicateStoragesWithSplitContentsAndSavedRows(string duplicateStorage) {
        using var source = IndependentChildContainer(onDemand: false, includeSavedChild: true, out _, duplicateStorage: duplicateStorage);
        var failure = Assert.Throws<ReportException>(() => CrystalReport.LoadIndependentChildReport(source, new byte[16], 1, true, 240));
        Assert.Equal("CRYSTAL_SUBREPORT_UNSUPPORTED", failure.Code);
        Assert.Contains("storage is ambiguous", failure.Message);
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void NativeIndependentFooterUsesItsOwnDataAndKeepsTheAuthoredPageBreak(bool useSavedData) {
        using var source = IndependentChildContainer(onDemand: false, includeSavedChild: true, out _, positioned: true);
        var (definition, saved) = CrystalReport.LoadReport(source, new byte[16], useSavedData, 240);
        using var parent = saved ?? ShortRows(19, -20);
        using var child = ShortRows(31, 42);
        int requests = 0;
        var options = new ReportData {
            Culture = CultureInfo.InvariantCulture,
            Tables = { ["Records"] = parent },
            SubreportResolver = (request, _) => {
                Assert.False(useSavedData);
                Assert.Equal("Subdocument 1", request.ChildId);
                Assert.Empty(request.Parameters);
                Assert.Null(request.DetailRowIndex);
                Assert.Equal(typeof(short), request.Columns["Items.Code"]);
                requests++;
                return child;
            }
        };
        var parentResult = definition.Compile(ReportOutputs.Xml).Prepare(options).Run();
        Assert.Equal(0, requests);
        Assert.Equal(parent.Rows.Cast<DataRow>().Select(row => Assert.IsType<short>(row["Items.Code"])).OrderByDescending(value => value),
            parentResult.Tables.Single().Rows.Cast<DataRow>().Select(row => Assert.IsType<short>(row["Items.Code"])));

        var plan = definition.Compile(ReportOutputs.Pdf | ReportOutputs.Xml);
        if (useSavedData) {
            options.MaxRows = parent.Rows.Count + 1;
            var limited = Assert.Throws<OfficeLimitExceededException>(() => plan.Prepare(options));
            Assert.Equal("REPORT_SUBREPORT_DATA_LIMIT", limited.Code);
            options.MaxRows = parent.Rows.Count + 2;
        }
        var prepared = plan.Prepare(options);
        child.Clear();
        var result = prepared.Run();
        Assert.Equal(useSavedData ? 0 : 1, requests);
        Assert.Equal(2, result.PageCount);
        var childValues = result.Pages[1].Items.OfType<PlacedReportText>().Select(text => text.Value);
        Assert.Equal(useSavedData ? new[] { "7.00", "-12.00" } : new[] { "42.00", "31.00" }, childValues);
        using var pdf = new MemoryStream();
        result.SaveAsPdf(pdf);
        using var document = PdfDocument.Load(pdf.ToArray());
        Assert.Contains(useSavedData ? "-12.00" : "31.00", document.ExtractText());

        var package = RdlWriter.BuildPackage(definition, OfficeLossPolicy.Report, default);
        using var manifest = new MemoryStream(package.Manifest);
        var part = Assert.Single(XDocument.Load(manifest).Root!.Elements("Subreport"));
        Assert.Equal("Subdocument 1", (string?)part.Attribute("sourceId"));
        Assert.Empty(part.Elements("Parameter"));
        using var main = new MemoryStream(package.Reports.Single(report => report.File == "Report.rdl").Bytes);
        var xml = XDocument.Load(main);
        var ns = xml.Root!.Name.Namespace;
        var invocation = Assert.Single(xml.Descendants(ns + "Subreport"));
        var footer = invocation.Ancestors(ns + "Rectangle").First();
        Assert.Equal("Start", (string?)footer.Element(ns + "PageBreak")?.Element(ns + "BreakLocation"));
    }

    private static DataTable ShortRows(params short[] values) {
        var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(short));
        foreach (short value in values) rows.Rows.Add(value);
        return rows;
    }

    [Theory]
    [InlineData(false, true)]
    [InlineData(true, true)]
    [InlineData(true, false)]
    public async Task StaticChildrenUseOnlyTheApprovedPlacementAndRows(bool linked, bool onDemand) {
        using var source = linked ? SharedNumberReport(onDemand ? "StaticDetail" : "DirectDetail")
            : IndependentChildContainer(true, false, out _, positioned: true, definitionsOnly: true);
        var settings = new CrystalReportLoadOptions { ExpandOnDemandSubreports = onDemand };
        var invocation = Assert.Single(CrystalReport.ReadDefinition(source, settings).Subreports);
        Assert.Equal(onDemand, invocation.OnDemand);
        Assert.Equal(linked ? 1 : 0, invocation.Links.Count);
        if (onDemand) {
            source.Position = 0;
            var normal = CrystalReport.Load(source);
            Assert.Equal("CRYSTAL_PRINT_UNSUPPORTED", Assert.Throws<ReportException>(() => normal.Compile(ReportOutputs.Pdf)).Code);
        }

        source.Position = 0;
        var definition = await CrystalReport.LoadAsync(source, settings);
        using var parent = definition.CreateDataTable("Records");
        using var child = linked ? new DataTable() : ShortRows(31, 42);
        if (linked) {
            parent.Rows.Add(11, "Omitted", "B");
            parent.Rows.Add(10, "Live", "A");
            child.Columns.Add("Amount", typeof(double));
            child.Columns.Add("Parent", typeof(int));
            child.Rows.Add(10.25d, 10);
            child.Rows.Add(1500d, 11);
            child.Rows.Add(-2d, 10);
        } else {
            parent.Rows.Add((short)19);
            parent.Rows.Add((short)-20);
        }
        int requests = 0;
        var options = new ReportData {
            Culture = CultureInfo.InvariantCulture,
            Tables = { ["Records"] = parent },
            SubreportResolver = (request, token) => {
                token.ThrowIfCancellationRequested();
                requests++;
                if (linked) {
                    Assert.Equal(0, request.DetailRowIndex);
                    Assert.Equal(10d, Assert.Single(request.Parameters).Value);
                } else {
                    Assert.Null(request.DetailRowIndex);
                    Assert.Empty(request.Parameters);
                }
                return child;
            }
        };
        var table = definition.Compile(ReportOutputs.ExcelData).Prepare(options).Run();
        Assert.Equal(linked ? 1 : 2, Assert.Single(table.Tables).Rows.Count);
        Assert.Equal(0, requests);
        var prepared = definition.Compile(ReportOutputs.Pdf).Prepare(options);
        child.Clear();
        foreach (var run in new[] { prepared.Run(), prepared.Run() }) {
            var values = run.Pages.SelectMany(page => page.Items.OfType<PlacedReportText>()).Select(text => text.Value);
            Assert.Equal(linked ? new[] { "Live", "10.25", "-2.00" } : new[] { "19.00", "-20.00", "42.00", "31.00" }, values);
        }
        Assert.Equal(1, requests);
        if (onDemand) {
            var failure = Assert.Throws<OfficeConversionException>(() => RdlWriter.BuildPackage(definition, OfficeLossPolicy.Report, default));
            Assert.Contains(failure.Report.Diagnostics, item => item.Code == "RDL_EXPORT_CRYSTAL_ON_DEMAND");
        }
    }

    [Fact]
    public void NativeIndependentFooterWithNoSavedChildKeepsTheSavedParentDataRoute() {
        using var source = IndependentChildContainer(onDemand: false, includeSavedChild: false, out _, positioned: true);
        var (definition, saved) = CrystalReport.LoadReport(source, new byte[16], true, 240);
        using var parent = Assert.IsType<DataTable>(saved);
        var options = new ReportData { Tables = { ["Records"] = parent } };
        var result = definition.Compile(ReportOutputs.Xml).Prepare(options).Run();
        Assert.Equal(2, Assert.Single(result.Tables).Rows.Count);
        var issue = Assert.Throws<ReportException>(() => definition.Compile(ReportOutputs.Pdf));
        Assert.Equal("CRYSTAL_PRINT_UNSUPPORTED", issue.Code);
        Assert.Contains("no saved records", issue.Message);
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void NativeIndependentFooterCatalogLimitKeepsTheParentDataRoute(bool useSavedData) {
        using var source = IndependentChildContainer(onDemand: false, includeSavedChild: true, out int definitionBytes, positioned: true);
        byte[] key = new byte[16];
        int rootCatalogBytes;
        using (var compound = new OfficeCompoundFileReader.ReadSession(source, OfficeCompoundReadOptions.Default, true, default))
        using (var catalog = compound.OpenStream("DataSourceManager 1l")) {
            int inspected = 0;
            rootCatalogBytes = CrystalDefinitionPayload.Read(catalog, new LegacyImportLimits(), key, default, ref inspected, schema: 0x0701).Length;
        }
        source.Position = 0;
        const int rootBatchBytes = 28; // 22-byte header and two 3-byte records.
        var limits = new LegacyImportLimits { MaxResourceBytes = definitionBytes + rootCatalogBytes + (useSavedData ? rootBatchBytes : 0) + 1 };
        var (definition, saved) = CrystalReport.LoadReport(source, key, useSavedData, 240, limits);
        using var rows = saved ?? new DataTable();
        if (!useSavedData) {
            rows.Columns.Add("Items.Code", typeof(short));
            rows.Rows.Add((short)20);
        }
        var result = definition.Compile(ReportOutputs.Xml).Prepare(new ReportData { Tables = { ["Records"] = rows } }).Run();
        Assert.Equal(rows.Rows.Count, Assert.Single(result.Tables).Rows.Count);
        var issue = Assert.Throws<ReportException>(() => definition.Compile(ReportOutputs.Pdf));
        Assert.Equal("CRYSTAL_PRINT_LIMIT", issue.Code);
    }

    [Fact]
    public void NativeIndependentFooterWithAmbiguousChildInputKeepsTheParentDataRoute() {
        using var source = IndependentChildContainer(onDemand: false, includeSavedChild: false, out _, positioned: true,
            caseDistinctChildField: true);
        var (definition, _) = CrystalReport.LoadReport(source, new byte[16], false, 240);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(short));
        rows.Rows.Add((short)20);
        var result = definition.Compile(ReportOutputs.Xml).Prepare(new ReportData { Tables = { ["Records"] = rows } }).Run();
        Assert.Equal((short)20, Assert.Single(Assert.Single(result.Tables).Rows.Cast<DataRow>())["Items.Code"]);
        var issue = Assert.Throws<ReportException>(() => definition.Compile(ReportOutputs.Pdf));
        Assert.Equal("CRYSTAL_PRINT_UNSUPPORTED", issue.Code);
        Assert.Contains("uniquely named, typed input columns", issue.Message);
    }

    [Fact]
    public void NativeIndependentFooterContinuesBetweenChildBandsAndCountsEveryParentPage() {
        using var source = IndependentChildContainer(onDemand: false, includeSavedChild: false, out _, positioned: true,
            footerFurniture: true);
        var (definition, _) = CrystalReport.LoadReport(source, new byte[16], false, 240);
        using var parent = new DataTable();
        parent.Columns.Add("Items.Code", typeof(short));
        parent.Rows.Add((short)101);
        using var child = parent.Clone();
        for (short i = 1; i <= 20; i++) child.Rows.Add(i);
        int requests = 0;
        var prepared = definition.Compile(ReportOutputs.Pdf | ReportOutputs.HtmlResponsive).Prepare(new ReportData {
            Tables = { ["Records"] = parent }, Culture = CultureInfo.InvariantCulture, MaxPages = 4,
            SubreportResolver = (_, _) => { requests++; return child; }
        });
        child.Clear();
        var result = prepared.Run();
        string[] labels = Enumerable.Range(1, 20).Reverse().Select(value => value.ToString("0.00", CultureInfo.InvariantCulture)).ToArray();
        Assert.Collection(result.Pages,
            page => Assert.Equal(new[] { "1/4", "101.00" }, Text(page)),
            page => {
                Assert.Equal(new[] { "2/4", "Independent details" }.Concat(labels.Take(6)), Text(page));
                Assert.Equal(33d, page.Items.OfType<PlacedReportText>().Single(item => item.Value == "Independent details").Rectangle.Top);
            },
            page => {
                Assert.Equal(new[] { "3/4" }.Concat(labels.Skip(6).Take(7)), Text(page));
                Assert.Equal(30d, page.Items.OfType<PlacedReportText>().Single(item => item.Value == "14.00").Rectangle.Top);
            },
            page => Assert.Equal(new[] { "4/4" }.Concat(labels.Skip(13)), Text(page)));
        var body = Assert.Single(result.FlowSections).Body.SelectMany(band => band.Items.OfType<PlacedReportText>()).Select(item => item.Value);
        Assert.Equal(new[] { "101.00", "Independent details" }.Concat(labels), body);
        using var pdf = new MemoryStream();
        result.SaveAsPdf(pdf);
        using var document = PdfDocument.Load(pdf.ToArray());
        Assert.Contains("4/4", document.ExtractText());
        Assert.Equal(4, prepared.Run().PageCount);
        Assert.Equal(1, requests);

        static IEnumerable<string> Text(ReportPage page) => page.Items.OfType<PlacedReportText>().Select(item => item.Value);
    }

    [Fact]
    public void NativeIndependentFooterRejectsAnIndivisibleChildBandThatCannotFit() {
        using var source = IndependentChildContainer(onDemand: false, includeSavedChild: false, out _, positioned: true,
            footerFurniture: true, childDetailHeight: 4200);
        var (definition, _) = CrystalReport.LoadReport(source, new byte[16], false, 240);
        using var parent = new DataTable();
        parent.Columns.Add("Items.Code", typeof(short));
        using var child = parent.Clone();
        child.Rows.Add((short)7);
        child.Rows.Add((short)8);
        var prepared = definition.Compile(ReportOutputs.Pdf).Prepare(new ReportData {
            Tables = { ["Records"] = parent }, MaxPages = 2, SubreportResolver = (_, _) => child
        });
        var issue = Assert.Throws<ReportException>(() => prepared.Run());
        Assert.Equal("REPORT_SUBREPORT_OVERFLOW", issue.Code);
        Assert.Equal("ChildPlacement", issue.Location);
    }

    [Fact]
    public void NativeIndependentFooterCanContinueAfterAFirstPageWithOnlyATitle() {
        using var source = IndependentChildContainer(onDemand: false, includeSavedChild: false, out _, positioned: true,
            footerFurniture: true, firstPageOnlyParentTitle: true);
        var (definition, _) = CrystalReport.LoadReport(source, new byte[16], false, 240);
        using var parent = new DataTable();
        parent.Columns.Add("Items.Code", typeof(short));
        using var child = parent.Clone();
        for (short i = 1; i <= 10; i++) child.Rows.Add(i);
        var prepared = definition.Compile(ReportOutputs.Pdf).Prepare(new ReportData {
            Tables = { ["Records"] = parent }, Culture = CultureInfo.InvariantCulture, MaxPages = 3,
            SubreportResolver = (_, _) => child
        });
        Assert.Collection(prepared.Run().Pages,
            page => Assert.Equal(new[] { "Parent title" }, Text(page)),
            page => Assert.Equal(new[] { "Independent details", "10.00", "9.00", "8.00", "7.00", "6.00", "5.00", "4.00" }, Text(page)),
            page => Assert.Equal(new[] { "3.00", "2.00", "1.00" }, Text(page)));

        static IEnumerable<string> Text(ReportPage page) => page.Items.OfType<PlacedReportText>().Select(item => item.Value);
    }

    [Fact]
    public void NativeIndependentFooterCanBreakBeforeAnAuthoredEmptyChildBand() {
        using var source = IndependentChildContainer(onDemand: false, includeSavedChild: false, out _, positioned: true,
            footerFurniture: true, childDetailHeight: 2900, childDetailSpacer: 800);
        var (definition, _) = CrystalReport.LoadReport(source, new byte[16], false, 240);
        using var parent = new DataTable();
        parent.Columns.Add("Items.Code", typeof(short));
        using var child = parent.Clone();
        child.Rows.Add((short)7);
        var result = definition.Compile(ReportOutputs.Pdf).Prepare(new ReportData {
            Tables = { ["Records"] = parent }, Culture = CultureInfo.InvariantCulture, MaxPages = 3,
            SubreportResolver = (_, _) => child
        }).Run();
        Assert.Equal(3, result.PageCount);
        Assert.Equal(new[] { "2/3", "Independent details", "7.00" }, result.Pages[1].Items.OfType<PlacedReportText>().Select(item => item.Value));
        var footer = result.Pages[2].Items.OfType<PlacedReportText>().Single(item => item.Value == "Child end");
        Assert.Equal(70d, footer.Rectangle.Top);
    }

    [Theory]
    [InlineData("PageNumber = 1", true)]
    [InlineData("PageNumber <> 1", false)]
    [InlineData("2.0 > PageNumber", true)]
    public void NativeChildRunIndependentlyResolvesItsOneTimeTitleAtPageOne(string condition, bool suppress) {
        using var source = IndependentChildContainer(onDemand: false, includeSavedChild: false, out _, positioned: true,
            footerFurniture: true, firstPageChildCondition: condition);
        var (definition, _) = CrystalReport.LoadIndependentChildReport(source, new byte[16], 1, false, 240);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(short));
        rows.Rows.Add((short)7);
        var options = new ReportData { Tables = { ["Records"] = rows }, Culture = CultureInfo.InvariantCulture };
        var result = definition.Compile(ReportOutputs.Pdf | ReportOutputs.HtmlResponsive).Prepare(options).Run();
        var placed = Assert.Single(result.Pages).Items.OfType<PlacedReportText>().ToArray();
        Assert.Equal(suppress ? new[] { "7.00" } : new[] { "Independent details", "7.00" }, placed.Select(item => item.Value));
        Assert.Equal(suppress ? 10d : 30d, placed[placed.Length - 1].Rectangle.Top);
        Assert.Equal(suppress ? 0 : 1, Assert.Single(result.FlowSections).Header.Items.Count);

        using var output = new MemoryStream();
        ReportResultExports.SaveRdl(definition, output, OfficeLossPolicy.Report);
        var xml = XDocument.Load(output);
        var values = xml.Descendants(xml.Root!.Name.Namespace + "Value").Select(value => value.Value);
        Assert.Equal(!suppress, values.Contains("Independent details"));
    }

    [Fact]
    public void NativeEmbeddedChildDoesNotFoldItsPageConditionAsAnIndependentReport() {
        using var source = IndependentChildContainer(onDemand: false, includeSavedChild: false, out _, positioned: true,
            footerFurniture: true, firstPageChildCondition: "PageNumber = 1");
        var (definition, _) = CrystalReport.LoadReport(source, new byte[16], false, 240);
        var issue = Assert.Throws<ReportException>(() => definition.Compile(ReportOutputs.Pdf));
        Assert.Equal("CRYSTAL_PRINT_UNSUPPORTED", issue.Code);
        Assert.Contains("Page-number section suppression", issue.Message);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void IndependentNativePageHeaderChildRepeatsOnePreparedSnapshotOnEveryPage(bool legacy) {
        using var source = IndependentChildContainer(onDemand: false, includeSavedChild: false, out _, positioned: true,
            childDetailHeight: 250, legacyChildMinor: legacy ? 2 : null, pageHeaderPlacement: true);
        var (definition, _) = CrystalReport.LoadReport(source, new byte[16], false, 240);
        using var parent = new DataTable();
        parent.Columns.Add("Items.Code", typeof(short));
        foreach (short id in new short[] { 101, 102, 103, 104 }) parent.Rows.Add(id);
        using var child = parent.Clone();
        child.Rows.Add((short)7);
        child.Rows.Add((short)-12);
        int requests = 0;
        var options = new ReportData {
            Culture = CultureInfo.InvariantCulture,
            MaxRows = 6,
            Tables = { ["Records"] = parent },
            SubreportResolver = (request, _) => {
                Assert.Equal(ReportBandKind.PageHeader, request.Site.Band);
                Assert.Null(request.PageNumber);
                Assert.Null(request.DetailRowIndex);
                Assert.Empty(request.Parameters);
                requests++;
                return child;
            }
        };
        Assert.Equal(4, Assert.Single(definition.Compile(ReportOutputs.ExcelData).Prepare(options).Run().Tables).Rows.Count);
        Assert.Equal(0, requests);

        var prepared = definition.Compile(ReportOutputs.Pdf).Prepare(options);
        child.Clear();
        var result = prepared.Run();
        Assert.Equal(4, result.PageCount);
        Assert.Equal(1, requests);
        Assert.Equal(new[] { "104.00", "103.00", "102.00", "101.00" }, result.Pages.Select(page => {
            var texts = page.Items.OfType<PlacedReportText>().ToArray();
            Assert.Equal(new[] { "7.00", "-12.00" }, texts.Take(2).Select(text => text.Value));
            Assert.Equal(texts[1].Rectangle.Top + texts[1].Rectangle.Height, texts[2].Rectangle.Top);
            if (legacy) {
                var frame = Assert.Single(page.Items.OfType<PlacedReportFilledBox>(), box => box.Stroke is not null);
                Assert.Equal(new ReportRectangle(40, 13, 270, 35), frame.Rectangle);
                Assert.Equal(new ReportBoxStroke(0, 1), frame.Stroke);
                var background = Assert.Single(page.Items.OfType<PlacedReportFilledBox>(), box => box.IsInlineSectionBackground);
                Assert.Equal(new ReportRectangle(40, 13, 270, 10), background.Rectangle);
                var rule = Assert.Single(page.Items.OfType<PlacedReportRule>());
                Assert.Equal(new ReportRectangle(46, 15, 0, 26.5), rule.Rectangle);
                Assert.Equal(new PlacedReportItem[] { frame, background, rule }, page.Items.Take(3));
            }
            return texts[2].Value;
        }));

        using var destination = new MemoryStream();
        destination.WriteByte(42);
        var failure = Assert.Throws<OfficeConversionException>(() => ReportResultExports.SaveRdl(definition, destination, OfficeLossPolicy.Report));
        Assert.Contains(failure.Report.Diagnostics, item => item.Code == "RDL_EXPORT_CRYSTAL_PAGE_HEADER_SUBREPORT");
        var package = Assert.Throws<OfficeConversionException>(() => RdlWriter.BuildPackage(definition, OfficeLossPolicy.Report, default));
        Assert.Contains(package.Report.Diagnostics, item => item.Code == "RDL_EXPORT_CRYSTAL_PAGE_HEADER_SUBREPORT");
        Assert.Equal(new byte[] { 42 }, destination.ToArray());
    }

    [Fact]
    public void IndependentNativePageHeaderChildRejectsRecordDependentSectionVisibilityBeforeResolvingData() {
        using var source = IndependentChildContainer(onDemand: false, includeSavedChild: false, out _, positioned: true,
            pageHeaderPlacement: true, suppressPageHeaderForFirstRecord: true);
        var (definition, _) = CrystalReport.LoadReport(source, new byte[16], false, 240);
        using var parent = new DataTable();
        parent.Columns.Add("Items.Code", typeof(short));
        parent.Rows.Add((short)104);
        parent.Rows.Add((short)103);

        var error = Assert.Throws<ReportException>(() => definition.Compile(ReportOutputs.Pdf).Prepare(new ReportData {
            Tables = { ["Records"] = parent },
            SubreportResolver = (_, _) => throw new InvalidOperationException("The child resolver must not run.")
        }));
        Assert.Equal("CRYSTAL_PRINT_UNSUPPORTED", error.Code);
        Assert.Contains("Record-dependent page-header subreport visibility", error.Message);
    }

    [Fact]
    public void IndependentNativePageHeaderChildRejectsRulePointingAtAnAuthoredEmptyPageHeader() {
        using var source = IndependentChildContainer(onDemand: false, includeSavedChild: false, out _, positioned: true,
            pageHeaderPlacement: true, legacyChildMinor: 2, emptyChildPageHeader: true);
        var (definition, _) = CrystalReport.LoadReport(source, new byte[16], false, 240);
        using var parent = new DataTable();
        parent.Columns.Add("Items.Code", typeof(short));
        parent.Rows.Add((short)104);

        // The child's print blocker belongs to the parent's presentation compile, not to a later run.
        var error = Assert.Throws<ReportException>(() => definition.Compile(ReportOutputs.Pdf));
        Assert.Equal("CRYSTAL_PRINT_UNSUPPORTED", error.Code);
        Assert.Contains("Inline vertical rules with authored page headers", error.Message);
        var rows = definition.Compile(ReportOutputs.ExcelData).Prepare(new ReportData {
            Tables = { ["Records"] = parent }
        }).Run();
        Assert.Equal((short)104, Assert.Single(rows.Tables.Single().Rows.Cast<DataRow>())["Items.Code"]);
    }

    private static byte[] InlineChildVerticalRule() => [
        .. Record(0x00aa, Record(0x00a9, Record(0x009e, Dword(0), Dword(320), new byte[8], Name("Rule"), Dword(-1),
            Record(0x0151), Record(0x0165), Name(string.Empty), new byte[10], [0, 1, 0]),
            Word(1), Word(120), Word(120), Word(0)), Word(0)),
        .. Record(0x00be, Word(120), Word(40)),
        .. Record(0x00fd, Record(0x00fc, Word(1), [0, 6], Word(1), new byte[4], Name(string.Empty), Name(string.Empty),
            Word(0), Name(string.Empty), [0, 0, 0, 0, 0, 0, 0, 1, 0, 6, 0, 0, 0, 0, 0, 0]), UnsetTextReferences(11)),
        .. Record(0x00ed, Record(0x00ec, [1, 0, 0, 0], new byte[6], Dword(0), Dword(-1), Dword(20),
            [1, 0, 0, 2, 0, 0, 0, 0, 0, 0, 0, 0]), UnsetTextReferences(11)),
        .. Record(0x00ab)
    ];

    private static MemoryStream IndependentChildContainer(bool onDemand, bool includeSavedChild, out int definitionBytes,
        bool includeUnrelatedPlacement = false, string? duplicateStorage = null, bool positioned = false,
        bool caseDistinctChildField = false, bool footerFurniture = false, int childDetailHeight = 500,
        bool firstPageOnlyParentTitle = false, int childDetailSpacer = 0, string? firstPageChildCondition = null,
        int? underlaidHeaderLeft = null, byte[]? parentParameter = null, int? legacyChildMinor = null,
        bool pageHeaderPlacement = false, bool suppressPageHeaderForFirstRecord = false, bool emptyChildPageHeader = false,
        bool childDefaultPrinterForm = false, bool definitionsOnly = false) {
        ushort section = onDemand ? (ushort)0x008d : (ushort)0x008f;
        byte[] program = [
            .. Field("Code", CrystalSavedFieldType.Int16), .. Sort("Items.Code", 0, direction: 1),
            .. (positioned ? Calculated("DisplayedCode", "ToText({Items.Code})", CrystalSavedFieldType.String,
                false, true, [Reference("Items.Code", 0, 0)]) : []),
            .. (footerFurniture ? Calculated("Page", "ToText(PageNumber,'#') + '/' + ToText(TotalPageCount,'#')",
                CrystalSavedFieldType.String, true, true, [Reference("Page Number", 3, 17), Reference("Total Page Count", 3, 15)],
                printPhase: true) : []),
            .. (footerFurniture ? TextFormula("ChildTitle", "'Independent details'", "Independent details".Length) : []),
            .. (firstPageChildCondition is null ? [] : PrintCondition("Section_Visibility", 22, firstPageChildCondition,
                [Reference("Page Number", 3, 17)], 5)),
            .. Formula("Record Selection", 1), .. Formula("Group Selection", 2), .. Formula("Saved Data Selection", 23),
            .. Record(0x0160, [0, 1, 2, 0, 0], Word(0), Word(0),
                [0, 2, .. new byte[5], 1, .. new byte[7], 1, 0, 1, .. new byte[9], 1, 0, 1, .. new byte[4]])
        ];
        byte[] emptyPromptDirectory = Record(0x016d, new byte[32]);
        byte[] parentProgram = parentParameter is null ? [.. emptyPromptDirectory, .. program,
            .. (suppressPageHeaderForFirstRecord ? PrintCondition("Section_Visibility", 22, "{Items.Code} = 104",
                [Reference("Items.Code", 0, 0)], 1) : [])] : [
            .. Record(0x016d, Dword(0), Dword(8), Dword(8), Dword(8), new byte[8], Dword(16), Dword(0)),
            .. program, .. parentParameter
        ];
        bool legacyPageHeader = pageHeaderPlacement && legacyChildMinor.HasValue;
        byte[] parent = positioned ? [.. (legacyPageHeader ? Record(0x0064, Word(10), Word(2), new byte[3], Name("Legacy parent")) : []),
            .. parentProgram, .. (pageHeaderPlacement
            ? PrintLayout(pageHeader: LinkedObject("ChildPlacement", 1, 0, [], detail: false, placement: (5400, 0), independent: true,
                legacyFramed: legacyPageHeader, onDemand: onDemand))
            : underlaidHeaderLeft is int left
            ? PrintLayout(header: LinkedObject("ChildPlacement", 1, 0, [], detail: false, placement: (9000, 0), independent: true, left: left, onDemand: onDemand))
            : PrintLayout(footer: [
            .. Record(0x008f, Record(0x008c, Dword(500), Word(0), Word(1), Name("ChildSection"))),
            .. Record(0x009d), .. Record(0x00ff,
                Record(0x00fe, [2, 0, 0, 0, 0, 0, 1, 0, 1, .. new byte[14], 255, 255, 255, 255,
                    .. new byte[8], .. Name(string.Empty), .. new byte[11]]), FooterUnsetReferences(14)),
            .. LinkedObject("ChildPlacement", 1, 0, [], detail: false, placement: (5400, 0), independent: true, onDemand: onDemand),
            .. Record(0x0090)
        ]))] : [
            .. parentProgram, .. Record(section, Record(0x008c, Dword(240), Word(0), Word(includeUnrelatedPlacement ? 2 : 1), Name("ChildSection"))),
            .. (includeUnrelatedPlacement ? Placement("Unavailable", 20) : []),
            .. Placement("ChildPlacement", 1), .. Record((ushort)(section + 1))
        ];
        byte[] Placement(string name, int id) => [
            .. Record(0x00a3, Record(0x009e, Dword(1200), Dword(240), new byte[8], Name(name)), Dword(id),
                [0, 1, 0, (byte)(onDemand ? 1 : 0), 0, 0, 0, 1, 0, 0, 255, 255, 0, 0, 0, 1, 0, 0, 255, 255, 0, 0]),
            .. Record(0x00be), .. Record(0x00fd), .. Record(0x00ed), .. Record(0x0101), .. Record(0x0008), .. Record(0x0102),
            .. Record(0x0104, Record(0x0103, Word(0))), .. Record(0x0105), .. Record(0x00a4)
        ];
        byte[] childHeader = legacyChildMinor is int minor ? [.. Word(10), .. Word(minor), 0, 0, 0] : [.. Word(12), .. new byte[5]];
        byte[] child = [.. Record(0x0064, childHeader, Name("Independent")), .. emptyPromptDirectory, .. program,
            .. (caseDistinctChildField ? [.. Field("CoDe", CrystalSavedFieldType.Int16),
                .. Calculated("AlternateCode", "{Items.CoDe}", CrystalSavedFieldType.Number, false, true,
                    [Reference("Items.CoDe", 0, 1)])] : Array.Empty<byte>()),
            .. (positioned ? PrintLayout(childPageRecords: childDefaultPrinterForm ? DefaultPrinterFormPage() : null) : [])];
        definitionBytes = parent.Length + child.Length;
        if (definitionsOnly) {
            return new MemoryStream(OfficeCompoundFileWriter.Write([
                new OfficeCompoundStream("Contents", DefinitionStream(parent)),
                new OfficeCompoundStream("Subdocument 1/Contents", DefinitionStream(child))
            ]));
        }
        byte[] container = OfficeCompoundFileWriter.Write([
            new OfficeCompoundStream("Contents", DefinitionStream(parent)),
            .. (parentParameter is null ? [] : new[] { new OfficeCompoundStream("PromptManager", new byte[16]) }),
            .. IndependentCachedRows(string.Empty, IndependentParentBatch),
            new OfficeCompoundStream("Subdocument 1/Contents", DefinitionStream(child)),
            .. (includeSavedChild ? IndependentCachedRows(duplicateStorage is null ? "Subdocument 1/" : "subdocument X/", IndependentChildBatch) : []),
            new OfficeCompoundStream("Subdocument 12/Contents", DefinitionStream(child)),
            .. IndependentCachedRows("Subdocument 12/", IndependentParentBatch)
        ]);
        if (duplicateStorage is not null) {
            int entry = container.AsSpan().IndexOf(Encoding.Unicode.GetBytes("subdocument X\0"));
            Assert.True(entry >= 0);
            Encoding.Unicode.GetBytes(duplicateStorage + "\0").CopyTo(container, entry);
        }
        return new MemoryStream(container);

        byte[] PrintLayout(byte[]? footer = null, byte[]? header = null, byte[]? pageHeader = null, byte[]? childPageRecords = null) => RecordScopedPageLayout(
            pageRecords: childPageRecords,
            includePageHeader: pageHeader is not null || footerFurniture && footer is not null && !firstPageOnlyParentTitle,
            pageHeaderObject: pageHeader, pageHeaderSectionName: pageHeader is not null ? "ChildHeader" : null,
            emptyPageHeader: pageHeader is null && emptyChildPageHeader,
            includeReportHeader: footerFurniture && footer is null, headerName: footer is null ? "@ChildTitle" : "@Page",
            headerIndex: footer is null ? 2 : 1, conditionalPageHeader: false,
            includeReportFooter: footer is null && childDetailSpacer > 0, nativeReportFooter: footer,
            reportFooterAreaBreak: footer is not null && !firstPageOnlyParentTitle,
            reportFooterObject: footer is null && childDetailSpacer > 0 ? InlineCalculatedTextObject(InlineLiteralRun("Child end")) : null,
            detailSpacer: footer is null ? childDetailSpacer : 0,
            reportHeaderBands: legacyPageHeader && pageHeader is null ? [(200, InlineChildVerticalRule(), false)]
                : header is not null ? [(500, header, false)] : footer is not null && firstPageOnlyParentTitle
                ? [(3400, InlineCalculatedTextObject(InlineLiteralRun("Parent title")), false)] : null,
            underlayReportHeader: header is not null ? 0 : null, underlaidHeaderName: "ChildSection",
            reportHeaderVisibility: footer is null && firstPageChildCondition is not null ? 3 : null,
            reportHeaderColorRef: legacyPageHeader && pageHeader is null ? 0xeeeeee : -1,
            pageHeaderVisibility: pageHeader is not null && suppressPageHeaderForFirstRecord ? 4 : null,
            displayedDetail: ("@DisplayedCode", 0, false, null), pageHeight: pageHeader is not null ? 1800 : 4500,
            detailHeight: pageHeader is not null ? 500 : footer is null ? childDetailHeight : 500);

    }

    private static OfficeCompoundStream[] IndependentCachedRows(string prefix, string batch) {
        byte[] records = Convert.FromBase64String(batch);
        byte[] field = SavedRecord(0x0007, 0x0701, SavedRecord(0x0041, 0x0701,
            SavedRecord(0x0040, 0x0701, Reference("Items.Code", 0, 0), Word(0)), Word(0), Word(1)));
        byte[] rows = SavedRecord(0x006d, 0x0800, Dword(2), Dword(3), Dword(0), Dword(records.Length), Word(0));
        byte[] directory = SavedRecord(0x002d, 0x0701, Word(3), new byte[4], Dword(2), new byte[12], Dword(3),
            new byte[26], Dword(records.Length), new byte[32], Word(1), new byte[6], rows);
        byte[] catalog = DefinitionStream([.. field, .. directory]);
        catalog[5] = 1;
        return [new OfficeCompoundStream(prefix + "DataSourceManager 1l", catalog),
            new OfficeCompoundStream(prefix + "SavedRecordsStream 3l", records)];

        static byte[] SavedRecord(ushort tag, ushort schema, params byte[][] payload) {
            var record = Record(tag, payload);
            record[2] = (byte)(schema >> 8);
            record[3] = (byte)schema;
            return record;
        }
    }
}
