using System.Data;
using System.Text;
using OfficeIMO.Core.Internal;
using OfficeIMO.Reporting.Crystal;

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

    private static MemoryStream IndependentChildContainer(bool onDemand, bool includeSavedChild, out int definitionBytes,
        bool includeUnrelatedPlacement = false, string? duplicateStorage = null) {
        ushort section = onDemand ? (ushort)0x008d : (ushort)0x008f;
        byte[] program = [
            .. Record(0x016d, new byte[32]), .. Field("Code", CrystalSavedFieldType.Int16), .. Sort("Items.Code", 0, direction: 1),
            .. Formula("Record Selection", 1), .. Formula("Group Selection", 2), .. Formula("Saved Data Selection", 23),
            .. Record(0x0160, [0, 1, 2, 0, 0], Word(0), Word(0),
                [0, 2, .. new byte[5], 1, .. new byte[7], 1, 0, 1, .. new byte[9], 1, 0, 1, .. new byte[4]])
        ];
        byte[] parent = [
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
        byte[] child = [.. Record(0x0064, Word(12), new byte[5], Name("Independent")), .. program];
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
