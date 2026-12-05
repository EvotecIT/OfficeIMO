using System.Data;
using System.Globalization;
using System.Text;
using System.Xml.Linq;
using OfficeIMO.Core.Internal;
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
    [InlineData(false)]
    [InlineData(true)]
    public void IndependentNativeChildReadsItsOwnSavedRecordsOrUsesApplicationRows(bool onDemand) {
        using var source = IndependentChildContainer(onDemand, includeSavedChild: true, out _, includeUnrelatedPlacement: true);
        byte[] key = new byte[16];
        var (definition, saved) = CrystalReportImport.LoadIndependentChildReport(source, key, 1, true, 240);
        using var owned = Assert.IsType<DataTable>(saved);
        Assert.Equal(typeof(short), owned.Columns["Items.Code"]!.DataType);
        var plan = definition.Compile(ReportOutputs.DataXml);
        Assert.Equal(new short[] { 7, -12 }, Values(plan, owned));

        source.Position = 0;
        var pushed = CrystalReportImport.LoadIndependentChildReport(source, key, 1, false, 240);
        Assert.Null(pushed.SavedData);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(short));
        rows.Rows.Add((short)31);
        rows.Rows.Add((short)42);
        Assert.Equal(new short[] { 42, 31 }, Values(pushed.Definition.Compile(ReportOutputs.DataXml), rows));

        static short[] Values(ReportPlan plan, DataTable data) =>
            plan.Prepare(new ReportRunOptions { Data = { ["Records"] = data } }).Run().Tables.Single().Rows.Cast<DataRow>()
                .Select(row => Assert.IsType<short>(row["Items.Code"])).ToArray();
    }

    [Fact]
    public void IndependentNativeChildCannotUseTheParentCacheOrAnUnreferencedStorage() {
        using var source = IndependentChildContainer(onDemand: false, includeSavedChild: false, out _);
        byte[] key = new byte[16];
        var missing = Assert.Throws<ReportException>(() => CrystalReportImport.LoadIndependentChildReport(source, key, 1, true, 240));
        Assert.Equal("CRYSTAL_SAVED_DATA_MISSING", missing.Code);
        Assert.Equal("Subdocument 1/DataSourceManager", missing.Location);

        source.Position = 0;
        var unreferenced = Assert.Throws<ReportException>(() => CrystalReportImport.LoadIndependentChildReport(source, key, 12, true, 240));
        Assert.Equal("CRYSTAL_SUBREPORT_MISSING", unreferenced.Code);
        Assert.Equal("Subdocument 12/Contents", unreferenced.Location);
    }

    [Fact]
    public void IndependentNativeChildCatalogSharesTheParentDefinitionByteBudget() {
        using var source = IndependentChildContainer(onDemand: false, includeSavedChild: true, out int definitionBytes);
        var limits = new OfficeLegacyImportLimits { MaxResourceBytes = definitionBytes + 1 };
        var failure = Assert.Throws<OfficeInspectionResourceLimitException>(() =>
            CrystalReportImport.LoadIndependentChildReport(source, new byte[16], 1, true, 240, limits));
        Assert.Equal("crystal-subreport-definition", failure.Owner);
        Assert.Equal(nameof(OfficeLegacyImportLimits.MaxResourceBytes), failure.LimitName);
    }

    [Fact]
    public void IndependentNativeChildCannotBypassAnAuthoredParentLink() {
        using var source = LinkedParentReport("LanguageCode");
        var failure = Assert.Throws<ReportException>(() => CrystalReportImport.LoadIndependentChildReport(source, [], 1, false, 240));
        Assert.Equal("CRYSTAL_SUBREPORT_UNSUPPORTED", failure.Code);
        Assert.Contains("requires a linked parent invocation", failure.Message);
    }

    [Theory]
    [InlineData("Subdocument 1")]
    [InlineData("subdocument 1")]
    public void IndependentNativeChildRejectsDuplicateStoragesWithSplitContentsAndSavedRows(string duplicateStorage) {
        using var source = IndependentChildContainer(onDemand: false, includeSavedChild: true, out _, duplicateStorage: duplicateStorage);
        var failure = Assert.Throws<ReportException>(() => CrystalReportImport.LoadIndependentChildReport(source, new byte[16], 1, true, 240));
        Assert.Equal("CRYSTAL_SUBREPORT_UNSUPPORTED", failure.Code);
        Assert.Contains("storage is ambiguous", failure.Message);
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void NativeIndependentFooterUsesItsOwnDataAndKeepsTheAuthoredPageBreak(bool useSavedData) {
        using var source = IndependentChildContainer(onDemand: false, includeSavedChild: true, out _, positioned: true);
        var (definition, saved) = CrystalReportImport.LoadReport(source, new byte[16], useSavedData, 240);
        using var parent = saved ?? ShortRows(19, -20);
        using var child = ShortRows(31, 42);
        int requests = 0;
        var options = new ReportRunOptions {
            Culture = CultureInfo.InvariantCulture,
            Data = { ["Records"] = parent },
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
        var parentResult = definition.Compile(ReportOutputs.DataXml).Prepare(options).Run();
        Assert.Equal(0, requests);
        Assert.Equal(parent.Rows.Cast<DataRow>().Select(row => Assert.IsType<short>(row["Items.Code"])).OrderByDescending(value => value),
            parentResult.Tables.Single().Rows.Cast<DataRow>().Select(row => Assert.IsType<short>(row["Items.Code"])));

        var plan = definition.Compile(ReportOutputs.Pdf | ReportOutputs.DataXml);
        if (useSavedData) {
            options.MaxRows = parent.Rows.Count + 1;
            var limited = Assert.Throws<ReportException>(() => plan.Prepare(options));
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

        var package = RdlWriter.BuildPackage(definition, OfficeConversionLossPolicy.Allow, default);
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

        static DataTable ShortRows(params short[] values) {
            var rows = new DataTable();
            rows.Columns.Add("Items.Code", typeof(short));
            foreach (short value in values) rows.Rows.Add(value);
            return rows;
        }
    }

    [Fact]
    public void NativeIndependentFooterWithNoSavedChildKeepsTheSavedParentDataRoute() {
        using var source = IndependentChildContainer(onDemand: false, includeSavedChild: false, out _, positioned: true);
        var (definition, saved) = CrystalReportImport.LoadReport(source, new byte[16], true, 240);
        using var parent = Assert.IsType<DataTable>(saved);
        var options = new ReportRunOptions { Data = { ["Records"] = parent } };
        var result = definition.Compile(ReportOutputs.DataXml).Prepare(options).Run();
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
            rootCatalogBytes = CrystalDefinitionPayload.Read(catalog, new OfficeLegacyImportLimits(), key, default, ref inspected, schema: 0x0701).Length;
        }
        source.Position = 0;
        const int rootBatchBytes = 28; // 22-byte header and two 3-byte records.
        var limits = new OfficeLegacyImportLimits { MaxResourceBytes = definitionBytes + rootCatalogBytes + (useSavedData ? rootBatchBytes : 0) + 1 };
        var (definition, saved) = CrystalReportImport.LoadReport(source, key, useSavedData, 240, limits);
        using var rows = saved ?? new DataTable();
        if (!useSavedData) {
            rows.Columns.Add("Items.Code", typeof(short));
            rows.Rows.Add((short)20);
        }
        var result = definition.Compile(ReportOutputs.DataXml).Prepare(new ReportRunOptions { Data = { ["Records"] = rows } }).Run();
        Assert.Equal(rows.Rows.Count, Assert.Single(result.Tables).Rows.Count);
        var issue = Assert.Throws<ReportException>(() => definition.Compile(ReportOutputs.Pdf));
        Assert.Equal("CRYSTAL_PRINT_LIMIT", issue.Code);
    }

    [Fact]
    public void NativeIndependentFooterWithAmbiguousChildInputKeepsTheParentDataRoute() {
        using var source = IndependentChildContainer(onDemand: false, includeSavedChild: false, out _, positioned: true,
            caseDistinctChildField: true);
        var (definition, _) = CrystalReportImport.LoadReport(source, new byte[16], false, 240);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(short));
        rows.Rows.Add((short)20);
        var result = definition.Compile(ReportOutputs.DataXml).Prepare(new ReportRunOptions { Data = { ["Records"] = rows } }).Run();
        Assert.Equal((short)20, Assert.Single(Assert.Single(result.Tables).Rows.Cast<DataRow>())["Items.Code"]);
        var issue = Assert.Throws<ReportException>(() => definition.Compile(ReportOutputs.Pdf));
        Assert.Equal("CRYSTAL_PRINT_UNSUPPORTED", issue.Code);
        Assert.Contains("uniquely named, typed input columns", issue.Message);
    }

    private static MemoryStream IndependentChildContainer(bool onDemand, bool includeSavedChild, out int definitionBytes,
        bool includeUnrelatedPlacement = false, string? duplicateStorage = null, bool positioned = false,
        bool caseDistinctChildField = false) {
        ushort section = onDemand ? (ushort)0x008d : (ushort)0x008f;
        byte[] program = [
            .. Record(0x016d, new byte[32]), .. Field("Code", CrystalSavedFieldType.Int16), .. Sort("Items.Code", 0, direction: 1),
            .. (positioned ? Calculated("DisplayedCode", "ToText({Items.Code})", CrystalSavedFieldType.String,
                false, true, [Reference("Items.Code", 0, 0)]) : []),
            .. Formula("Record Selection", 1), .. Formula("Group Selection", 2), .. Formula("Saved Data Selection", 23),
            .. Record(0x0160, [0, 1, 2, 0, 0], Word(0), Word(0),
                [0, 2, .. new byte[5], 1, .. new byte[7], 1, 0, 1, .. new byte[9], 1, 0, 1, .. new byte[4]])
        ];
        byte[] parent = positioned ? [.. program, .. PrintLayout(footer: [
            .. Record(0x008f, Record(0x008c, Dword(500), Word(0), Word(1), Name("ChildSection"))),
            .. Record(0x009d), .. Record(0x00ff,
                Record(0x00fe, [2, 0, 0, 0, 0, 0, 1, 0, 1, .. new byte[14], 255, 255, 255, 255,
                    .. new byte[8], .. Name(string.Empty), .. new byte[11]]), FooterUnsetReferences(14)),
            .. LinkedObject("ChildPlacement", 1, 0, [], detail: false, placement: (5400, 0), independent: true),
            .. Record(0x0090)
        ])] : [
            .. program, .. Record(section, Record(0x008c, Dword(240), Word(0), Word(includeUnrelatedPlacement ? 2 : 1), Name("ChildSection"))),
            .. (includeUnrelatedPlacement ? Placement("Unavailable", 20) : []),
            .. Placement("ChildPlacement", 1), .. Record((ushort)(section + 1))
        ];
        byte[] Placement(string name, int id) => [
            .. Record(0x00a3, Record(0x009e, Dword(1200), Dword(240), new byte[8], Name(name)), Dword(id),
                [0, 1, 0, (byte)(onDemand ? 1 : 0), 0, 0, 0, 1, 0, 0, 255, 255, 0, 0, 0, 1, 0, 0, 255, 255, 0, 0]),
            .. Record(0x00be), .. Record(0x00fd), .. Record(0x00ed), .. Record(0x0101), .. Record(0x0008), .. Record(0x0102),
            .. Record(0x0104, Record(0x0103, Word(0))), .. Record(0x0105), .. Record(0x00a4)
        ];
        byte[] child = [.. Record(0x0064, Word(12), new byte[5], Name("Independent")), .. program,
            .. (caseDistinctChildField ? [.. Field("CoDe", CrystalSavedFieldType.Int16),
                .. Calculated("AlternateCode", "{Items.CoDe}", CrystalSavedFieldType.Number, false, true,
                    [Reference("Items.CoDe", 0, 1)])] : Array.Empty<byte>()),
            .. (positioned ? PrintLayout() : [])];
        definitionBytes = parent.Length + child.Length;
        byte[] container = OfficeCompoundFileWriter.Write([
            new OfficeCompoundStream("Contents", DefinitionStream(parent)),
            .. CachedRows(string.Empty, IndependentParentBatch),
            new OfficeCompoundStream("Subdocument 1/Contents", DefinitionStream(child)),
            .. (includeSavedChild ? CachedRows(duplicateStorage is null ? "Subdocument 1/" : "subdocument X/", IndependentChildBatch) : []),
            new OfficeCompoundStream("Subdocument 12/Contents", DefinitionStream(child)),
            .. CachedRows("Subdocument 12/", IndependentParentBatch)
        ]);
        if (duplicateStorage is not null) {
            int entry = container.AsSpan().IndexOf(Encoding.Unicode.GetBytes("subdocument X\0"));
            Assert.True(entry >= 0);
            Encoding.Unicode.GetBytes(duplicateStorage + "\0").CopyTo(container, entry);
        }
        return new MemoryStream(container);

        static byte[] PrintLayout(byte[]? footer = null) => RecordScopedPageLayout(includePageHeader: false,
            includeReportFooter: false, nativeReportFooter: footer, reportFooterAreaBreak: footer is not null,
            displayedDetail: ("@DisplayedCode", 0, false, null), pageHeight: 4500);

        static OfficeCompoundStream[] CachedRows(string prefix, string batch) {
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
        }

        static byte[] SavedRecord(ushort tag, ushort schema, params byte[][] payload) {
            var record = Record(tag, payload);
            record[2] = (byte)(schema >> 8);
            record[3] = (byte)schema;
            return record;
        }
    }
}
