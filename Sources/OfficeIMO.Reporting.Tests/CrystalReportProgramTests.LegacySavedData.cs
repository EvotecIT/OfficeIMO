using System.Data;
using System.Text;
using OfficeIMO.Core.Internal;
using OfficeIMO.Legacy;
using OfficeIMO.Reporting.Crystal;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    [Fact]
    public void InspectionReportsFreshRowsForReadTimeTextWithoutBlockingSuppliedData() {
        using var source = LegacySavedRowsReport(readTimeText: true).Source;
        var inspection = CrystalReport.InspectReport(source, null, 200);
        Assert.Null(inspection.DataDiagnostic);
        Assert.NotNull(inspection.Definition);
        Assert.Equal(2, inspection.DeclaredSavedRows);
        Assert.Equal("CRYSTAL_SAVED_READ_PASS_REFRESH_REQUIRED", inspection.SavedDataDiagnostic?.Code);
        using var rows = inspection.Definition.CreateDataTable("Records");
        rows.Rows.Add(2m, new DateTime(2026, 1, 2), 7);
        var data = new ReportData { Tables = { ["Records"] = rows } };
        var run = inspection.Definition.Compile(ReportOutputs.ExcelData).Prepare(data).Run();
        Assert.Equal(7, Assert.Single(Assert.Single(run.Tables).Rows.Cast<DataRow>())["Orders.Id"]);
    }

    [Theory]
    [InlineData("{Orders.Id} = CurrentCEUserID", true)]
    [InlineData("{Orders.Id} = 7 and SelectionLocale = 'fr-CA'", true)]
    [InlineData("{Orders.Id} > Rnd(0)", true)]
    [InlineData("{Orders.Id} = 7 and 'Filename' = 'Filename'", false)]
    public void SavedReadinessRequiresFreshRowsForASelectionThatCanChangeBetweenRuns(string expression, bool refresh) {
        byte[] attributes = new byte[19];
        attributes[2] = 1;
        using var source = LegacySavedRowsReport(selection: Formula("Record Selection", 1, expression,
            dependency: Reference("Orders.Id", 0, 2), flags: attributes)).Source;

        var result = CrystalReport.InspectReport(source, null, 200);
        Assert.Equal(2, result.DeclaredSavedRows);
        Assert.NotNull(result.Definition);
        Assert.Null(result.DataDiagnostic);
        Assert.Equal(refresh ? "CRYSTAL_SAVED_PARAMETER_REFRESH_REQUIRED" : null, result.SavedDataDiagnostic?.Code);
    }

    // Independent fixtures with a synthetic zero key. The primary rows contain Currency, Date and Int32.
    private const string LegacySavedRows = "eqJ64qo4ZTG8v997QVYRdrWZSQpFQDxxBdnb6l0Dg6rAKK33EeWZdEBjwDXgU6LhwUZE";
    private const string LegacyUnqualifiedCurrency = "eqJ64qo4ZTG8v997QVYRdpXqmzWN41O9+qEHlceX0M6Dja7zcG4YM+mNgosIIEfuivLe8w==";
    private const string LegacyOutOfRangeDate = "eqJ64qo4ZTG8v997QVYRdrWZSQpFQDxxxV4wSp+bjcxcxEfzKeoAh6S/hR02YUl3V619";
    private const string LegacyFormulaRows = "D1h7vJPmxdXcoXcbo49osi/AQPeb5EfH8MgNZwksZ1c=";
    private const string LegacyWrongFormulaHeader = "D1h7u5PmxdXcoXcbo49ost7vTAUaayUWzsWkjscgvj4=";
    private const string LegacyOversizedFormulaRows = "D1h7vJPmxdXcoXcbo49osi/AQPeb5EfH8MhtZz/HOtql";

    [Fact]
    public void UnsupportedSelectionAllowsOnlyExplicitUnfilteredExtractionAndInertInspection() {
        using var source = LegacySavedRowsReport(selection: Formula("Record Selection", 1, "Unknown({Orders.Id})",
            dependency: Reference("Orders.Id", 0, 2))).Source;
        var options = new CrystalReportLoadOptions { FormatKey = new byte[16], UseSavedData = true };
        Assert.Throws<NotSupportedException>(() => CrystalReport.Load(source, options));

        source.Position = 0;
        var selection = CrystalReport.ReadFormulas(source, options).Single(f => f.Kind == 1);
        Assert.Equal("Unknown({Orders.Id})", selection.Expression);
        Assert.Equal("Orders.Id", Assert.Single(selection.Dependencies));

        source.Position = 0;
        using var rows = CrystalReport.ReadSavedRecords(source, options);
        Assert.Equal(new[] { 1042, -13 }, rows.Rows.Cast<DataRow>().Select(r => (int)r["Orders.Id"]));
        Assert.Equal(40944.4655m, rows.Rows[0]["Orders.Amount"]);

        source.Position = 0;
        options.FormatKey = null;
        Assert.Equal("CRYSTAL_FORMAT_KEY_REQUIRED",
            Assert.Throws<ReportException>(() => CrystalReport.ReadSavedRecords(source, options)).Code);
    }

    [Theory]
    [InlineData(true, false)]
    [InlineData(false, false)]
    [InlineData(true, true)]
    public void NativeCrystalElevenReadsTypedDatabaseRowsWithAnActiveCacheOrInactiveLegacySpan(bool hasFormulaCache, bool compactOptions) {
        using var native = LegacySavedRowsReport(cacheVariant: hasFormulaCache ? -1 : 7, compactOptions: compactOptions).Source;
        var (definition, data) = CrystalReport.LoadReport(native, new byte[16], useSavedData: true, 200);
        using var saved = Assert.IsType<DataTable>(data);
        var result = definition.Compile(ReportOutputs.ExcelData).Prepare(new ReportData {
            Tables = { ["Records"] = saved }
        }).Run();
        var rows = Assert.Single(result.Tables);
        Assert.Equal(new[] { "Orders.Amount", "Orders.OrderDate", "Orders.Id" },
            rows.Columns.Cast<DataColumn>().Select(column => column.ColumnName));
        Assert.Equal(40944.4655m, Assert.IsType<decimal>(rows.Rows[0]["Orders.Amount"]));
        Assert.Equal(new DateTime(2003, 12, 11), Assert.IsType<DateTime>(rows.Rows[0]["Orders.OrderDate"]));
        Assert.Equal(1042, Assert.IsType<int>(rows.Rows[0]["Orders.Id"]));
        Assert.Equal(-12.01m, Assert.IsType<decimal>(rows.Rows[1]["Orders.Amount"]));
        Assert.True(rows.Rows[1].IsNull("Orders.OrderDate"));
        Assert.Equal(-13, Assert.IsType<int>(rows.Rows[1]["Orders.Id"]));
    }

    [Theory]
    [InlineData(0, "FormulaRecordsStream 4l")]
    [InlineData(1, "formula cache has a different length")]
    [InlineData(2, "formula cache batch header")]
    [InlineData(3, "formula cache length without any batches")]
    [InlineData(4, "allocation is shared")]
    [InlineData(5, "formula cache batch exceeds its declared decoded size")]
    [InlineData(6, "formula cache length without any batches")]
    public void NativeSavedReportRejectsAnUnmatchedFormulaCache(int variant, string reason) {
        using var native = LegacySavedRowsReport(cacheVariant: variant).Source;
        var failure = Assert.Throws<InvalidDataException>(() => CrystalReport.ReadSavedData(native, new byte[16]));
        Assert.Contains(reason, failure.Message, StringComparison.OrdinalIgnoreCase);
    }

    [Theory]
    [InlineData(LegacyUnqualifiedCurrency, "outside the qualified Currency precision")]
    [InlineData(LegacyOutOfRangeDate, "outside the qualified date-only value profile")]
    public void NativeSavedReportRejectsDatabaseValuesOutsideTheirWireType(string batch, string reason) {
        using var native = LegacySavedRowsReport(databaseBatch: batch).Source;
        var failure = Assert.Throws<NotSupportedException>(() => CrystalReport.ReadSavedData(native, new byte[16]));
        Assert.Contains(reason, failure.Message, StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public void NativeSavedReportCountsBothDatabaseAndFormulaCacheBytesAgainstTheLimit() {
        var (source, metadataBytes) = LegacySavedRowsReport();
        using var native = source;
        const int rowHeaderBytes = 18 + 2 * 2;
        var limits = new LegacyImportLimits { MaxResourceBytes = metadataBytes + 2 * rowHeaderBytes + 2 * (21 + 9) };
        using var rows = CrystalReport.ReadSavedData(native, new byte[16], limits);
        Assert.Equal(2, rows.Rows.Count);

        native.Position = 0;
        limits.MaxResourceBytes--;
        var failure = Assert.Throws<OfficeLimitExceededException>(() =>
            CrystalReport.ReadSavedData(native, new byte[16], limits));
        Assert.Equal(nameof(limits.MaxResourceBytes), failure.LimitName);
    }

    private static (MemoryStream Source, int MetadataBytes) LegacySavedRowsReport(string databaseBatch = LegacySavedRows, int cacheVariant = -1,
        bool compactOptions = false, byte[]? selection = null, bool readTimeText = false) {
        byte[] cachedRows = Convert.FromBase64String(databaseBatch);
        byte[] formulas = Convert.FromBase64String(cacheVariant switch {
            2 => LegacyWrongFormulaHeader,
            5 => LegacyOversizedFormulaRows,
            _ => LegacyFormulaRows
        });
        bool inactiveFormulaSpan = cacheVariant == 7;
        byte[] definition = [
            .. Record(0x0064, Word(11), new byte[5], Name("Saved report")),
            .. Record(0x016d, new byte[24]),
            .. Field("Amount", CrystalSavedFieldType.Currency),
            .. Field("OrderDate", CrystalSavedFieldType.Date),
            .. Field("Id", CrystalSavedFieldType.Int32),
            .. readTimeText ? Calculated("Labels",
                "WhileReadingRecords; Global StringVar Trail; Trail := Trail & ToText({Orders.Id}, 0); Trail",
                CrystalSavedFieldType.String, false, true, [Reference("Orders.Id", 0, 2)],
                fieldEvaluation: true, recurringGlobal: true) : [],
            .. (selection ?? Formula("Record Selection", 1)), .. Formula("Group Selection", 2),
            .. readTimeText ? Record(0x0116, Word(1)) : [],
            .. readTimeText ? Record(0x0118, Name("Trail"), [7, 1]) : [],
            .. readTimeText ? Record(0x0117) : [],
            .. Record(0x0160, [0, 1, 2, 0, 0], Word(1), Word(1),
                [0, 2, 0, 0, 0, 0, 0, 1, 0, 0, 0, 0, 0, 0, 0, 1, 0, 1, 0, 0, 0, 0, 0, 0, 0, 0],
                compactOptions ? [0, 1, 0, 1] : [0, 1, 0, 1, 0, 0, 0, 0])
        ];
        byte[] directory = FixtureRecord(0x2d, 0x0701, Word(21), Dword(inactiveFormulaSpan ? 0 : 9), Dword(2), new byte[12],
            Dword(3), Word(0x0900), Dword(0), Word(0x0900), Dword(inactiveFormulaSpan ? 0 : 4), Word(cacheVariant == 6 ? 0x0800 : 0x0900),
            Dword(0), Word(0x0900), Word(0),
            Dword(0), Dword(cachedRows.Length), Dword(0), Dword(formulas.Length), new byte[24],
            Word(1), Word(cacheVariant is 3 or 6 or 7 ? 0 : 1), Word(0), Word(0),
            FixtureRecord(0x6d, 0x0800, Dword(2), Dword(21), Dword(0), Dword(cachedRows.Length), Word(0), new byte[10]),
            inactiveFormulaSpan ? [] : FixtureRecord(0x6d, 0x0800, Dword(2), Dword(9), Dword(0), Dword(formulas.Length), Word(0), new byte[10]),
            Dword(0), [8], new byte[9], Dword(0), [8], new byte[9]);
        byte[] catalog = [.. CatalogField("Orders.Amount", 0, 1), .. CatalogField("Orders.OrderDate", 1, 9),
            .. CatalogField("Orders.Id", 2, 13), .. directory];
        byte[] encodedCatalog = DefinitionStream(catalog);
        encodedCatalog[4] = 7;
        encodedCatalog[5] = 1;
        OfficeCompoundStream[] aliases = cacheVariant == 4 ? [new OfficeCompoundStream("Extra snapshot", formulas)] : [];
        OfficeCompoundStream[] cache = inactiveFormulaSpan ? [] : [new OfficeCompoundStream(
            cacheVariant == 0 ? "FormulaRecordsStream 5l" : "FormulaRecordsStream 4l",
            cacheVariant == 1 ? formulas.Take(formulas.Length - 1).ToArray() : formulas)];
        byte[] compound = OfficeCompoundFileWriter.Write([
            new OfficeCompoundStream("Contents", DefinitionStream(definition)),
            new OfficeCompoundStream("DataSourceManager 2l", encodedCatalog),
            new OfficeCompoundStream("SavedRecordsStream 3l", cachedRows),
            .. cache,
            .. aliases
        ]);
        if (cacheVariant == 4) {
            int formulaEntry = compound.AsSpan().IndexOf(Encoding.Unicode.GetBytes("FormulaRecordsStream 4l\0"));
            int aliasEntry = compound.AsSpan().IndexOf(Encoding.Unicode.GetBytes("Extra snapshot\0"));
            Assert.True(formulaEntry >= 0 && aliasEntry >= 0);
            // CFB directory entries store the first sector at byte 116.
            compound.AsSpan(formulaEntry + 116, 4).CopyTo(compound.AsSpan(aliasEntry + 116, 4));
        }
        return (new MemoryStream(compound), definition.Length + catalog.Length);

        static byte[] CatalogField(string name, int ordinal, int position) => FixtureRecord(0x07, 0x0701,
            FixtureRecord(0x41, 0x0701, FixtureRecord(0x40, 0x0701, Name(name), [0], Word(ordinal), Word(ordinal)),
                Word(0), Word(position)));

        static byte[] FixtureRecord(byte tag, ushort schema, params byte[][] parts) {
            byte[] body = parts.SelectMany(part => part).ToArray();
            return [0xa0, tag, .. Word(schema), .. Word(body.Length), .. body];
        }
    }
}
