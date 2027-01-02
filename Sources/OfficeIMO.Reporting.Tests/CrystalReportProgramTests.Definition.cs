using OfficeIMO.Core.Internal;
using OfficeIMO.Legacy;
using OfficeIMO.Reporting.Crystal;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    [Fact]
    public void DefinitionRetainsColumnDimensionsAfterUnsupportedNamesAndLocatesAreaStyling() {
        byte[] columns = Record(0x006c, Name("Label"), Name(string.Empty), Dword(200), Dword(0), Dword(40), Dword(50));
        byte[] prefix = [.. columns, .. Record(0x0086), .. Record(0x009b, [4], Word(0)), .. Record(0x008a, Dword(0), Word(0))];
        byte[] style = Record(0x00ff, Record(0x00fe, [4], Word(0), Word(0), Word(1), Word(1), new byte[14], Dword(0x112233)));
        using var report = new MemoryStream(OfficeCompoundFileWriter.Write([
            new OfficeCompoundStream("Contents", DefinitionStream([.. prefix, .. style, .. Record(0x008b),
                .. Record(0x008a, Dword(0), Word(0)), .. Record(0x008b), .. Record(0x0087)]))
        ]));
        var definition = CrystalReport.ReadDefinition(report);
        Assert.False(definition.IsComplete);
        Assert.Equal(OfficeLength.Points(10), definition.PageSetup.ColumnWidth);
        Assert.Equal(OfficeLength.Points(2), definition.PageSetup.ColumnGap);
        Assert.Equal(OfficeLength.Points(2.5), definition.PageSetup.RowGap);
        Assert.Contains(definition.Findings, issue => issue.Location == "Contents@0");
        Assert.Contains(definition.Findings, issue => issue.Location == "Contents@" + prefix.Length);
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void ReusedChildRetainsLinkedAndOrdinaryParametersInEitherPlacementOrder(bool unlinkedFirst) {
        var (root, child) = SharedNumberDefinitions(null);
        child = [.. child, .. LanguageParameter("Threshold", 1)];
        byte[] unlinked = [
            .. Record(0x008d, Record(0x008c, Dword(240), Word(0), Word(1), Name("Header"))),
            .. UnlinkedPlacement("Other", 1, false), .. Record(0x008e)
        ];
        byte[] parent = unlinkedFirst ? [.. unlinked, .. root] : [.. root, .. unlinked];
        using var report = new MemoryStream(OfficeCompoundFileWriter.Write([
            new OfficeCompoundStream("Contents", DefinitionStream(parent)),
            new OfficeCompoundStream("Subdocument 1/Contents", DefinitionStream(child)),
            new OfficeCompoundStream("Subdocument 1/PromptManager", new byte[16])
        ]));
        var placements = CrystalReport.ReadDefinition(report).Subreports;
        Assert.Equal(2, placements.Count);
        Assert.Empty(placements[unlinkedFirst ? 0 : 1].Links);
        var linked = placements[unlinkedFirst ? 1 : 0];
        Assert.NotNull(linked.Definition);
        Assert.Same(placements[0].Definition, placements[1].Definition);
        Assert.Equal([Assert.Single(linked.Links).Parameter, "Threshold"], linked.Definition.Parameters.Select(parameter => parameter.Name));
    }

    [Fact]
    public void DefinitionRetainsInertContentAndLocatesGapsWhenExecutionIsUnsupported() {
        var before = Field("Code", CrystalSavedFieldType.Int32);
        var contents = DefinitionStream([.. before, .. Record(0x0301, [1, 2, 3]),
            .. Field("Amount", CrystalSavedFieldType.Currency)]);
        using var report = new MemoryStream(OfficeCompoundFileWriter.Write([
            new OfficeCompoundStream("Contents", contents),
            new OfficeCompoundStream("QESession", [1, 2, 3])
        ]));
        Assert.Throws<NotSupportedException>(() => CrystalReport.Load(report));
        report.Position = 0;
        var definition = CrystalReport.ReadDefinition(report, new CrystalReportLoadOptions { UseSavedData = true });

        Assert.False(definition.IsComplete);
        Assert.Equal(new[] { "Code", "Amount" }, definition.Fields.Select(field => field.Name));
        Assert.Equal(CrystalFieldType.Currency, definition.Fields[1].DataType);
        Assert.False(definition.Fields is IList<CrystalField>);
        Assert.Contains(definition.Findings, issue => issue.Code == "CRYSTAL_DEFINITION_PARTIAL"
            && issue.Location == "Contents@" + before.Length);
        Assert.Contains(definition.Findings, issue => issue.Location == "QESession" && issue.Code == "CRYSTAL_QESESSION_UNSUPPORTED");
        Assert.Contains(definition.Findings, issue => issue.Code == "CRYSTAL_SAVED_DATA_MISSING");
        Assert.True(report.CanRead);
    }

    [Fact]
    public void ComparisonNotesADifferentQuerySessionWithoutInterpretingIt() {
        static CrystalReportDefinition Read(byte last) {
            using var report = new MemoryStream(OfficeCompoundFileWriter.Write([
                new OfficeCompoundStream("Contents", DefinitionStream(Field("Code", CrystalSavedFieldType.Int32))),
                new OfficeCompoundStream("QESession", [1, 2, last])
            ]));
            return CrystalReport.ReadDefinition(report);
        }

        var first = Read(3);
        Assert.DoesNotContain(first.Compare(Read(3)), change => change.Property == "QuerySession");
        Assert.Contains(first.Compare(Read(4)), change => change is { Kind: CrystalChangeKind.Unresolved, Property: "QuerySession" });
    }

    [Theory]
    [InlineData(7, true)]
    [InlineData(8, false)]
    [InlineData(90, false)]
    public void LayoutReferencesResolveAfterTheSectionWithoutExecutingTheCondition(int slot, bool complete) {
        const string expression = "UnimplementedCall()";
        byte[] directory = [.. Reference("@Object_Visibility", 1, slot), .. UnsetTextReferences(13)];
        byte[] layout = RecordScopedPageLayout(includePageHeader: false, includeReportFooter: false, conditionalDetail: true,
            displayedDetail: ("@Description", 3, false, directory));
        using var report = BlankSectionReport([.. layout, .. DeclarativeDefinition(extraFormulas: [
            .. PrintCondition("Object_Visibility", 22, expression, []),
            .. PrintCondition("Section_Visibility", 22, "False", [])
        ])]);
        var definition = CrystalReport.ReadDefinition(report);
        Assert.Equal(complete, definition.IsComplete);
        var section = Assert.Single(definition.Sections);
        Assert.Equal(("Visibility", "@Section_Visibility"), Assert.Single(section.Conditions));
        Assert.Equal(("Visibility", "@Object_Visibility"), Assert.Single(Assert.Single(section.Objects).Conditions));
        Assert.Equal(expression, Assert.Single(definition.Formulas, rule => rule.Name == "Object_Visibility").Expression);
        if (!complete) {
            var finding = Assert.Single(definition.Findings);
            Assert.Equal("CRYSTAL_DEFINITION_PARTIAL", finding.Code);
            Assert.Equal("Contents@" + layout.AsSpan().IndexOf(directory), finding.Location);
        }
    }

    [Fact]
    public void GroupReferencesResolveAfterTheirDeclarationAndKeepMissingNamesVisible() {
        var group = Group(1, parent: ("Accounts.Parent", 1));
        CrystalReportDefinition Read(bool missing) {
            byte[] data = [
                .. Definition(Record(0x0064, Word(14), new byte[3]), groupLayout: [.. group, .. Record(0x00e6)],
                    groupName: missing ? [] : null, regionType: CrystalSavedFieldType.Int32),
                .. Field("Parent", CrystalSavedFieldType.Int32)
            ];
            using var report = new MemoryStream(OfficeCompoundFileWriter.Write([
                new OfficeCompoundStream("Contents", DefinitionStream(data))
            ]));
            return CrystalReport.ReadDefinition(report);
        }

        var valid = Read(false);
        Assert.True(valid.IsComplete);
        Assert.Equal("Accounts.Parent", Assert.Single(valid.Groups).ParentField);
        var partial = Read(true);
        Assert.False(partial.IsComplete);
        Assert.Equal("Accounts.Parent", Assert.Single(partial.Groups).ParentField);
        Assert.StartsWith("Contents@", Assert.Single(partial.Findings).Location, StringComparison.Ordinal);
    }

    [Fact]
    public void DefinitionKeepsChartScopesAndLinkedSelectionsSeparateFromTheParent() {
        using var monthly = MonthlyReport();
        var report = CrystalReport.ReadDefinition(monthly);
        var chart = Assert.Single(report.UnplacedObjects);
        Assert.Equal(CrystalObjectKind.Chart, chart.Kind);
        var category = Assert.Single(chart.Groups);
        Assert.Equal(CrystalGroupInterval.Month, category.Interval);
        Assert.Equal("Group #3 Name", category.Name);
        Assert.Equal("@Detail Value Grid #3 Order", category.OrderFormula);
        Assert.Equal("Accounts.Units", Assert.Single(chart.Measures).Field);
        var month = Assert.Single(report.Groups);
        Assert.Equal(CrystalGroupInterval.Month, month.Interval);
        Assert.Equal("Group #1 Name", month.Name);
        Assert.Equal("@Group #1 Order", month.OrderFormula);
        Assert.Equal(CrystalTotalOperation.Sum, Assert.Single(report.Summaries).Operation);
        Assert.True(Assert.Single(report.Parameters).IsOptional);

        using var mapReport = MapGridReport(2);
        var mapDefinition = CrystalReport.ReadDefinition(mapReport);
        Assert.Empty(mapDefinition.Groups);
        var map = Assert.Single(mapDefinition.UnplacedObjects);
        Assert.Equal(CrystalObjectKind.Map, map.Kind);
        Assert.Equal(2, map.Groups.Count);
        Assert.Equal("@Value", Assert.Single(map.Measures).Field);

        using var linked = SharedNumberReport();
        var root = CrystalReport.ReadDefinition(linked);
        var child = Assert.Single(root.Subreports);
        Assert.Equal("ParentId", Assert.Single(child.Links).Parameter);
        Assert.NotNull(child.Definition);
        Assert.Contains(child.Definition.Fields, field => field.Name == "Amount");
        Assert.DoesNotContain(root.Fields, field => field.Name == "Amount");
        Assert.Contains(root.Formulas, formula => formula.Purpose == CrystalFormulaPurpose.RecordSelection && formula.Expression == "{Items.Id} <= 10");
        var placement = Assert.Single(root.Sections.SelectMany(section => section.Objects), item => item.Kind == CrystalObjectKind.Subreport);
        Assert.Equal(child.ObjectName, placement.Name);
        Assert.Equal(2700, placement.LeftTwips);
        Assert.Equal(5500, placement.WidthTwips);
        Assert.True(placement.CanGrow);
        Assert.True(placement.Border?.Frame);
        Assert.True(child.Definition.IsComplete);
        Assert.True(root.IsComplete);
    }

    [Fact]
    public void DefinitionRetainsReadableSiblingsAndLocatesTheMissingChild() {
        using var report = UnlinkedParentReport(false, parent: [
            .. Record(0x008d, Record(0x008c, Dword(240), Word(0), Word(2), Name("Header"))),
            .. UnlinkedPlacement("Missing", 2, true), .. UnlinkedPlacement("Other", 1, true, option: 7),
            .. Record(0x008e)
        ]);
        var definition = CrystalReport.ReadDefinition(report);
        Assert.Collection(definition.Subreports, missing => {
            Assert.True(missing.OnDemand);
            Assert.Equal("Missing", missing.ObjectName);
            Assert.Null(missing.Definition);
        }, other => {
            Assert.True(other.OnDemand);
            Assert.Equal("Other", other.ObjectName);
            Assert.NotNull(other.Definition);
        }, available => {
            Assert.Equal("Child definition", available.Name);
            Assert.NotNull(available.Definition);
        });
        Assert.Same(definition.Subreports[1].Definition, definition.Subreports[2].Definition);
        Assert.Contains(definition.Findings, issue => issue.Code == "CRYSTAL_SUBREPORT_SETTINGS_UNSUPPORTED");
        Assert.Contains(definition.Findings, issue => issue.Code == "CRYSTAL_SUBREPORT_MISSING"
            && issue.Location == "Subdocument 2/Contents");
    }

    [Fact]
    public void DefinitionPreservesInertSqlAndReportsUnrecognizedAggregateMetadata() {
        byte[] field = Field("Amount", CrystalSavedFieldType.Currency);
        using var valid = new MemoryStream(OfficeCompoundFileWriter.Write([
            new OfficeCompoundStream("Contents", DefinitionStream([.. field, .. CurrencySummary("Items.Amount", 0, false)]))
        ]));
        Assert.True(CrystalReport.ReadDefinition(valid).IsComplete);

        byte[] total = Record(0x007f, Record(0x007e, Record(0x0071, [1]), new byte[4],
            Reference("Items.Amount", 0, 0), Reference(string.Empty, 0, 0xffff), new byte[4]), Word(1), Word(0));
        using var report = new MemoryStream(OfficeCompoundFileWriter.Write([
            new OfficeCompoundStream("Contents", DefinitionStream([.. field, .. total,
                .. SqlExpressionDeclaration("Projected", "round(Amount)")]))
        ]));
        var definition = CrystalReport.ReadDefinition(report);
        Assert.Equal("Items.Amount", Assert.Single(definition.Summaries).Field);
        Assert.Equal(("Projected", "round(Amount)"), Assert.Single(definition.SqlExpressions));
        Assert.False(definition.IsComplete);
        Assert.Contains(definition.Findings, issue => issue.Location == "Contents@" + field.Length);
    }

    [Theory]
    [InlineData(-1, false)]
    [InlineData(1, true)]
    public void SavedDirectoryRemainsInspectableWithoutReturningProtectedRows(int variant, bool truncatedCache) {
        using var report = LegacySavedRowsReport(cacheVariant: variant).Source;
        var definition = CrystalReport.ReadDefinition(report);
        Assert.Equal(2, definition.DeclaredSavedRows);
        Assert.Equal(new[] { (0, "Orders.Amount"), (1, "Orders.OrderDate"), (2, "Orders.Id") }, definition.SavedFields);
        Assert.Equal(truncatedCache, definition.Findings.Any(d => d.Code == "CRYSTAL_SAVED_STREAM_LENGTH"
            && d.Location == "FormulaRecordsStream 4l"));

        report.Position = 0;
        var requested = CrystalReport.ReadDefinition(report, new CrystalReportLoadOptions { UseSavedData = true });
        Assert.Equal(definition.DeclaredSavedRows, requested.DeclaredSavedRows);
        Assert.Contains(requested.Findings, d => d.Code == (truncatedCache ? "CRYSTAL_SAVED_STREAM_LENGTH" : "CRYSTAL_FORMAT_KEY_REQUIRED"));
    }

    [Fact]
    public void DefinitionSharesItsItemAllowanceWithTheRequestedSnapshot() {
        byte[] catalog = DefinitionStream(Saved(7, Saved(0x41, Saved(0x40, Reference("Items.Code", 0, 0), Word(0)),
            Word(0), Word(1))));
        catalog[5] = 1;
        using var report = new MemoryStream(OfficeCompoundFileWriter.Write([
            new OfficeCompoundStream("Contents", DefinitionStream(Field("Code", CrystalSavedFieldType.Int32))),
            new OfficeCompoundStream("DataSourceManager 0l", catalog)
        ]));
        var options = new CrystalReportLoadOptions { Limits = new LegacyImportLimits { MaxItems = 1 }, UseSavedData = true };
        Assert.Throws<OfficeLimitExceededException>(() => CrystalReport.ReadDefinition(report, options));
    }

    [Fact]
    public async Task DefinitionUsesOneBoundedAsyncReadAndLeavesOwnershipWithTheCaller() {
        byte[] bytes = OfficeCompoundFileWriter.Write([
            new OfficeCompoundStream("Contents", DefinitionStream(Field("Amount", CrystalSavedFieldType.Currency)))
        ]);
        using var source = new AsyncDefinitionInput(bytes);
        var options = new CrystalReportLoadOptions { MaxInputBytes = bytes.Length };
        var definition = await CrystalReport.ReadDefinitionAsync(source, options);
        Assert.True(definition.IsComplete);
        Assert.Equal("Amount", Assert.Single(definition.Fields).Name);
        Assert.Equal(bytes.Length, source.BytesRead);
        Assert.True(source.CanRead);

        options.MaxInputBytes = 32;
        using var other = new AsyncDefinitionInput(bytes);
        await Assert.ThrowsAnyAsync<OperationCanceledException>(() =>
            CrystalReport.ReadDefinitionAsync(other, options, new CancellationToken(canceled: true)));
        Assert.Equal(0, other.BytesRead);
        await Assert.ThrowsAsync<OfficeLimitExceededException>(() => CrystalReport.ReadDefinitionAsync(other, options));
        Assert.Equal(33, other.BytesRead);
        Assert.True(other.CanRead);
    }

    private sealed class AsyncDefinitionInput(byte[] data) : Stream {
        private bool _disposed;
        private bool _ended;
        internal int BytesRead { get; private set; }

        public override Task<int> ReadAsync(byte[] buffer, int offset, int count, CancellationToken cancellationToken) {
            cancellationToken.ThrowIfCancellationRequested();
            if (_ended || _disposed) throw new InvalidOperationException();
            int size = Math.Min(Math.Min(127, count), data.Length - BytesRead);
            Buffer.BlockCopy(data, BytesRead, buffer, offset, size);
            BytesRead += size;
            _ended = size == 0;
            return Task.FromResult(size);
        }

        public override bool CanRead => !_disposed;
        public override bool CanSeek => false;
        public override bool CanWrite => false;
        public override long Length => throw new NotSupportedException();
        public override long Position { get => throw new NotSupportedException(); set => throw new NotSupportedException(); }
        public override void Flush() => throw new NotSupportedException();
        public override int Read(byte[] buffer, int offset, int count) => throw new NotSupportedException();
        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
        public override void SetLength(long value) => throw new NotSupportedException();
        public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();
        protected override void Dispose(bool disposing) {
            _disposed = true;
            base.Dispose(disposing);
        }
    }
}
