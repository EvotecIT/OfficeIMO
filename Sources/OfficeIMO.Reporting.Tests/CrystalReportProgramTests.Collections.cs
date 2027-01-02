using OfficeIMO.Core.Internal;
using OfficeIMO.Reporting.Crystal;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    [Fact]
    public void DefinitionComparisonPreservesLiteralTextAndChildScopeAndNeverCertifiesAnIncompleteRead() {
        static CrystalReportDefinition Caption(string expression) {
            using var report = BasicCalculatedFieldReport(expression, basicSyntax: false);
            return CrystalReport.ReadDefinition(report);
        }

        var original = Caption("ToText({Items.Code},0) & ' units'");
        Assert.Empty(original.Compare(Caption("ToText ( {Items.Code} ,0) & ' units' // comment")));
        var text = Assert.Single(original.Compare(Caption("ToText({Items.Code},0) & 'units'")));
        Assert.Equal((CrystalChangeKind.Changed, "Expression"), (text.Kind, text.Property));

        using var root = SharedNumberReport();
        using var changed = SharedNumberReport("Scaled");
        var nested = Assert.Single(CrystalReport.ReadDefinition(root).Compare(CrystalReport.ReadDefinition(changed)));
        Assert.StartsWith("Report/Subreports[0]/Formulas[", nested.Location, StringComparison.Ordinal);
        Assert.Equal("Expression", nested.Property);

        using var unknown = BlankSectionReport(Record(0x0301, [1, 2, 3]));
        var incomplete = CrystalReport.ReadDefinition(unknown);
        Assert.Equal(CrystalChangeKind.Unresolved, Assert.Single(incomplete.Compare(incomplete)).Kind);
        Assert.ThrowsAny<OperationCanceledException>(() => original.Compare(incomplete, new CancellationToken(true)));
    }

    [Fact]
    public void DrawingComparisonResolvesAuthoredEndpointsColorsAndStrokeStyles() {
        static MemoryStream Create(byte[] shape) {
            byte[] content = [.. Record(0x64, Word(14), new byte[5]), .. DeclarativeDefinition(),
                .. RecordScopedPageLayout(includeReportFooter: false, includePageHeader: false, pageHeight: 4200,
                    reportHeaderBands: [(500, shape, false)])];
            return BlankSectionReport(content);
        }

        static CrystalReportDefinition Read(byte[] shape) {
            using var input = Create(shape);
            return CrystalReport.ReadDefinition(input);
        }

        var rule = Read(NativeHorizontalRuleRecord(0, 120, 1600, 0x123456));
        Assert.True(rule.IsComplete);
        var line = Assert.Single(rule.Sections.SelectMany(s => s.Objects), item => item.Kind == CrystalObjectKind.Line);
        Assert.Equal((0, 2000, 120, 20, "Solid", (int?)0x563412, 0), line.Drawing);
        Assert.Empty(rule.Compare(Read(NativeHorizontalRuleRecord(0, 120, 1600, unchecked((int)0xff123456)))));
        var dotted = Read(NativeHorizontalRuleRecord(0, 120, 1600, 0x123456, style: 4));
        Assert.Equal("Drawing", Assert.Single(rule.Compare(dotted)).Property);
        Assert.False(Read(NativeHorizontalRuleRecord(0, 120, 1600, style: 2)).IsComplete);

        using var malformed = Create(NativeHorizontalRuleRecord(0, 120, 1600, 0x123456, sizing: [127]));
        var incomplete = CrystalReport.ReadDefinition(malformed);
        Assert.False(incomplete.IsComplete);
        Assert.Contains(rule.Compare(incomplete), change => change.Kind == CrystalChangeKind.Unresolved);
        malformed.Position = 0;
        var error = Assert.Throws<ReportException>(() => CrystalReport.Load(malformed).Compile(ReportOutputs.Pdf));
        Assert.Equal("CRYSTAL_PRINT_UNSUPPORTED", error.Code);

        var filled = Read(PageHeaderBox(section: 0));
        Assert.True(filled.IsComplete);
        var box = Assert.Single(filled.Sections.SelectMany(s => s.Objects), item => item.Kind == CrystalObjectKind.Box);
        Assert.Equal(0x785634, box.BackgroundRgb);
        Assert.Equal(100, box.Drawing?.CornerRadiusTwips);
        Assert.Null(box.Drawing?.StrokeRgb);
        Assert.Equal("Drawing", Assert.Single(filled.Compare(Read(PageHeaderBox(section: 0, radius: 0)))).Property);
    }

    [Fact]
    public void ComparisonResolvesTheConditionSlotAndDetectsChangesToPrintedSelectionText() {
        using var original = DiscountVisibilityReport();
        using var changed = DiscountVisibilityReport(headerVisibility: 9);
        var binding = Assert.Single(CrystalReport.ReadDefinition(original).Compare(CrystalReport.ReadDefinition(changed)));
        Assert.Equal("Conditions", binding.Property);

        static CrystalReportDefinition Read(string selection, bool printing = true) {
            var flags = new byte[19];
            flags[2] = flags[10] = 1;
            var filter = Formula("Record Selection", 1, selection, dependency: Reference("Items.Filter", 0, 2), flags: flags);
            var display = Calculated("Print", "RecordSelection", CrystalSavedFieldType.String, false, false, [], printPhase: printing);
            using var report = BlankSectionReport(DeclarativeDefinition(extraFields: Field("Filter", CrystalSavedFieldType.String),
                recordSelection: filter, extraFormulas: display));
            return CrystalReport.ReadDefinition(report);
        }

        const string expression = "{Items.Filter} = 'A'";
        var before = Read(expression);
        Assert.Equal("Evaluation", Assert.Single(before.Compare(Read(expression, printing: false))).Property);
        Assert.Equal("Expression", Assert.Single(before.Compare(Read(expression + " // visible"))).Property);
    }

    [Fact]
    public void ComparisonReportsOnlyAnAddedFieldWhenLaterPositionsMove() {
        static CrystalReportDefinition Read(bool added) {
            using var report = BlankSectionReport([
                .. Record(0x64, Word(14), new byte[3]),
                .. added ? Field("New.Id", CrystalSavedFieldType.Int32) : [],
                .. Record(0x0080, Record(0x007e, Record(0x0071, Name("Balance"), [7, 0, 8, 0, 0, 0, 1, 0, 0, 0, 0, 8]),
                    new byte[4], Reference("Accounts.Amount", 0, added ? 1 : 0), Reference(string.Empty, 0, 0xffff), new byte[4]),
                    Word(1), Reference("Jobs.Group.Id", 0, added ? 2 : 1), Word(0)),
                .. Field("Amount", CrystalSavedFieldType.Currency), .. Field("Group.Id", CrystalSavedFieldType.Int32)
            ]);
            return CrystalReport.ReadDefinition(report);
        }

        var change = Assert.Single(Read(added: false).Compare(Read(added: true)), item => item.Kind != CrystalChangeKind.Unresolved);
        Assert.Equal((CrystalChangeKind.Added, "Report/Fields[0]"), (change.Kind, change.Location));
    }

    [Fact]
    public void PageComparisonRetainsTheStoredSetupEvenWhenEveryMarginUsesThePrinterDefault() {
        static CrystalReportDefinition Read(byte[] setup) {
            var data = DefinitionStream([.. Record(0x64, Word(11), new byte[3]), .. setup]);
            using var input = new MemoryStream(OfficeCompoundFileWriter.Write([new OfficeCompoundStream("Contents", data)]));
            return CrystalReport.ReadDefinition(input);
        }

        byte[] defaults = Enumerable.Repeat(Dword(int.MinValue), 4).SelectMany(value => value).ToArray();
        var simple = Read(Record(0x0066, new byte[3], defaults));
        var printer = Read(Record(0x0066, [0, 4, 0], defaults));
        var extended = Read(VersionElevenPaperSetup(false));
        Assert.Null(printer.PageSetup.LeftTwips);
        Assert.Equal("PageSetup", Assert.Single(simple.Compare(printer)).Property);
        Assert.Equal("PageSetup", Assert.Single(printer.Compare(extended)).Property);
        Assert.False(Read(VersionElevenPaperSetup(false, unfamiliarOption: true)).IsComplete);
        Assert.False(Read([.. VersionElevenPaperSetup(false), .. Record(0x0066, new byte[3], defaults)]).IsComplete);

        static byte[] Device(int dpi) => [.. Record(5, Word(1)), .. Record(7, Dword(0x403), Word(1), Word(9), Word(dpi)), .. Record(6)];
        byte[] sheet = Record(0x66, new byte[3], defaults, CompactPortraitPageSetup(2));
        var low = Read([.. sheet, .. Device(300)]);
        var high = Read([.. sheet, .. Device(600)]);
        Assert.True(low.IsComplete && high.IsComplete);
        Assert.Equal("Paper", Assert.Single(low.Compare(high)).Property);
        Assert.Empty(low.Compare(Read([.. Device(300), .. Record(0x66, new byte[3], defaults, CompactPortraitPageSetup(0))])));
        Assert.False(Read([.. sheet, .. Device(300), .. Device(600)]).IsComplete);

        byte[] directory = [.. Record(5, Word(0)), .. Record(6)];
        byte[] rectangle = Record(0x18e, Dword(11904), Dword(16834), UnsetTextReferences(4), Word(1));
        byte[] extendedRectangle = Record(0x18e, Dword(11904), Dword(16834), UnsetTextReferences(4), Word(1), Word(0));
        Assert.True(Read([.. directory, .. rectangle]).IsComplete);
        Assert.False(Read([.. directory, .. extendedRectangle]).IsComplete);
        Assert.False(Read([.. rectangle, .. directory]).IsComplete);
    }

    [Fact]
    public void SearchChargesOneBitmapForRepeatedUsesAndKeepsTheBoundTableName() {
        string directory = Directory.CreateDirectory(Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N"))).FullName;
        try {
            var image = Picture(1000, 1000, 1200, 300, false, top: 25);
            byte[] contents = [.. DeclarativeDefinition(), .. RecordScopedPageLayout(
                includeReportFooter: false, conditionalPageHeader: false, headerHeight: 400, pageHeight: 1900,
                pageHeaderObject: image, secondHeaderBackground: image)];
            byte[] bitmap = EmbeddedBitmap();
            using var picture = BlankSectionReport(contents, new OfficeCompoundStream("Embedding 1/CONTENTS", bitmap));
            File.WriteAllBytes(Path.Combine(directory, "Picture.rpt"), picture.ToArray());

            var settings = CrystalReportLoadOptions.UntrustedDefaults;
            settings.Limits!.MaxResourceBytes = contents.Length + bitmap.Length + 80 * 20 * 4;
            settings.Limits.MaxImagePixels = 80 * 20;
            var exact = Assert.Single(CrystalReport.Search(directory, options: settings));
            Assert.Contains(exact.References, r => r.Kind == ReportReferenceKind.Field && r.Name == "Items.Code");
            Assert.False(exact.Blockers.ContainsKey("Load"));
            settings.Limits.MaxResourceBytes--;
            var tooSmall = Assert.Single(CrystalReport.Search(directory, options: settings));
            Assert.Contains("REPORT_INVENTORY_INSPECTION_LIMIT", tooSmall.Blockers["Load"]);

            using var dotted = BlankSectionReport(DeclarativeDefinition(extraFields: Field("Area.Code", CrystalSavedFieldType.Int32),
                extraFormulas: Calculated("Region", "{regions.area.code} + {Missing.Field.Id}", CrystalSavedFieldType.Number,
                    false, true, [Reference("Regions.Area.Code", 0, 2)])));
            File.WriteAllBytes(Path.Combine(directory, "Formula.rpt"), dotted.ToArray());
            var formula = Assert.Single(CrystalReport.Search(directory), r => r.RelativePath == "Formula.rpt");
            Assert.Equal(new[] { "Items", "Regions" }, formula.References.Where(r => r.Kind == ReportReferenceKind.Table)
                .Select(r => r.Name).OrderBy(n => n, StringComparer.Ordinal));
            Assert.Contains(formula.References, r => r.Kind == ReportReferenceKind.Field && r.Name == "Missing.Field.Id");
            Assert.Contains("CRYSTAL_SEARCH_EXPRESSION_UNSUPPORTED", formula.Blockers["Search"]);
        } finally {
            Directory.Delete(directory, recursive: true);
        }
    }

    [Fact]
    public void FolderSearchReportsExactReferencesAndBlockersEvenForUnrunnableFiles() {
        string directory = Directory.CreateDirectory(Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N"))).FullName;
        try {
            string folder = Directory.CreateDirectory(Path.Combine(directory, "Nested")).FullName;
            using var main = BlankSectionReport(DeclarativeDefinition());
            using var child = SharedNumberReport();
            using var total = BlankSectionReport([.. DeclarativeDefinition(codeType: CrystalSavedFieldType.Number),
                .. NativeRecordSummary(0, "Items.Code", 0, 6, 8, 0), .. RecordScopedPageLayout(
                    includePageHeader: false, includeReportFooter: false,
                    detailObject: StandaloneGroupName("Sum of Items.Code", 2, 0))]);
            using var text = BasicCalculatedFieldReport("'{Ghost.Hidden}' & ToText({Items.Code},0) // {Hidden.Comment}", false);
            static MemoryStream Prompt(string alias, string prompt) => BlankSectionReport([
                .. Record(0x64, Word(11), new byte[3]), .. Field("Area.Code", CrystalSavedFieldType.String),
                .. InventoryInput("Territories", 0, 11, multiple: true, lookup: alias + ".Area.Code", prompt: prompt)
            ]);
            static MemoryStream Running(int slot) => BlankSectionReport([
                .. Record(0x64, Word(14), new byte[3]),
                .. Record(0x016d, Dword(0), Dword(8), Dword(8), Dword(8), new byte[8], Dword(16), Dword(0)),
                .. Field("Amount", CrystalSavedFieldType.Currency),
                .. Record(0x0080, Record(0x007e, Record(0x0071, Name("Balance"), [7, 0, 8, 0, 0, 0, 1, 0, 0, 0, 0, 8]),
                    new byte[4], Reference("Accounts.Amount", 0, 0), Reference(string.Empty, 0, 0xffff), new byte[4]),
                    Word(1), Reference("#Jobs.Group.Id", 0, slot), Word(0)),
                .. Field("Group.Id", CrystalSavedFieldType.Int32), .. Field("Group.Id", CrystalSavedFieldType.Int32)
            ]);
            using var running = Running(1);
            using var rebound = Running(2);
            using var missing = Running(3);
            var prior = CrystalReport.ReadDefinition(running);
            Assert.True(prior.IsComplete);
            Assert.False(CrystalReport.ReadDefinition(missing).IsComplete);
            Assert.Equal("EvaluateOnChange", Assert.Single(prior.Compare(CrystalReport.ReadDefinition(rebound))).Property);
            using var choices = Prompt("Regions", "={Ghost.Hidden}");
            using var revised = Prompt("Locations", "Choose an area");
            var changes = CrystalReport.ReadDefinition(choices).Compare(CrystalReport.ReadDefinition(revised));
            Assert.Contains(changes, c => c.Location == "Report/Parameters[0]" && c.Property == "LookupField");
            Assert.Contains(changes, c => c.Location == "Report/Parameters[0]" && c.Property == "Prompt");
            using var operands = BlankSectionReport([
                .. Field("Start", CrystalSavedFieldType.Date), .. Field("End", CrystalSavedFieldType.Date),
                .. DayExpression(DaySubtraction, 1, 0), .. Field("Amount", CrystalSavedFieldType.Currency),
                .. SqlExpressionDeclaration("Balance", "`Accounts`.`Amount`")
            ]);
            using var linked = LinkedDetailReport(linkTable: "All.Rows", linkField: "Line.Amount").Report;
            File.WriteAllBytes(Path.Combine(folder, "Running.rpt"), running.ToArray());
            File.WriteAllBytes(Path.Combine(folder, "Binding.rpt"), linked.ToArray());
            File.WriteAllBytes(Path.Combine(folder, "Sql.rpt"), operands.ToArray());
            File.WriteAllBytes(Path.Combine(folder, "Choices.rpt"), choices.ToArray());
            File.WriteAllBytes(Path.Combine(directory, "Decl.rpt"), main.ToArray());
            File.WriteAllBytes(Path.Combine(directory, "Bad.rpt"), [1, 2, 3]);
            File.WriteAllBytes(Path.Combine(folder, "Linked.RPT"), child.ToArray());
            File.WriteAllBytes(Path.Combine(folder, "Formula.rpt"), text.ToArray());
            File.WriteAllBytes(Path.Combine(folder, "Total.rpt"), total.ToArray());
            File.WriteAllBytes(Path.Combine(folder, "Skip.bin"), main.ToArray());

            var all = CrystalReport.Search(directory);
            Assert.Equal(2, all.Count);
            var decl = all.Single(item => item.RelativePath == "Decl.rpt");
            Assert.Contains(decl.References, item => item.Kind == ReportReferenceKind.Table && item.Name == "Items");
            Assert.Contains(decl.References, item => item.Kind == ReportReferenceKind.Field && item.Name == "Items.Legacy");
            Assert.Contains(decl.References, item => item.Kind == ReportReferenceKind.Parameter && item.Name == "LanguageCode");
            Assert.Contains(decl.References, item => item.Kind == ReportReferenceKind.Formula && item.Name == "PriceLabel");
            Assert.NotEmpty(decl.Blockers["Pdf"]);
            Assert.NotEmpty(all.Single(item => item.RelativePath == "Bad.rpt").Blockers["Load"]);

            var filtered = CrystalReport.Search(directory, "liNES.", recurse: true);
            Assert.Equal(9, filtered.Count);
            var matching = Assert.Single(filtered, item => item.References.Count > 0);
            Assert.Equal("Linked.RPT", Path.GetFileName(matching.RelativePath));
            Assert.Contains(matching.References, item => item.Scope == "Report/Subreports[0]" && item.Name == "Lines.Amount");
            Assert.All(CrystalReport.Search(directory, "Hidden", recurse: true), item => Assert.Empty(item.References));
            var nested = CrystalReport.Search(directory, recurse: true);
            var triggers = nested.Single(item => Path.GetFileName(item.RelativePath) == "Running.rpt");
            Assert.Equal(new[] { "#Jobs", "Accounts" }, triggers.References.Where(r => r.Kind == ReportReferenceKind.Table)
                .Select(r => r.Name).OrderBy(n => n, StringComparer.Ordinal));
            var binding = nested.Single(item => Path.GetFileName(item.RelativePath) == "Binding.rpt");
            Assert.Equal(new[] { "All.Rows", "Items" }, binding.References.Where(r => r.Kind == ReportReferenceKind.Table)
                .Select(r => r.Name).OrderBy(n => n, StringComparer.Ordinal));
            Assert.Contains(binding.References, r => r.Kind == ReportReferenceKind.Field && r.Name == "All.Rows.Line.Amount");
            var sql = nested.Single(item => Path.GetFileName(item.RelativePath) == "Sql.rpt");
            Assert.Equal(new[] { "Accounts", "Items" }, sql.References.Where(r => r.Kind == ReportReferenceKind.Table)
                .Select(r => r.Name).OrderBy(n => n, StringComparer.Ordinal));
            Assert.Contains(sql.References, r => r.Kind == ReportReferenceKind.Field && r.Name == "Items.End");
            Assert.Contains(sql.References, r => r.Kind == ReportReferenceKind.Field && r.Name == "Items.Start");
            Assert.Contains(sql.References, r => r.Kind == ReportReferenceKind.Field && r.Name == "Accounts.Amount");
            var prompt = nested.Single(item => Path.GetFileName(item.RelativePath) == "Choices.rpt");
            Assert.Equal("Regions", Assert.Single(prompt.References, item => item.Kind == ReportReferenceKind.Table).Name);
            Assert.Contains(prompt.References, item => item.Kind == ReportReferenceKind.Field && item.Name == "Regions.Area.Code");
            var totals = nested.Single(item => Path.GetFileName(item.RelativePath) == "Total.rpt");
            Assert.Equal("Items", Assert.Single(totals.References, item => item.Kind == ReportReferenceKind.Table).Name);
            Assert.DoesNotContain(totals.References, item => item.Name == "Sum of Items.Code");
            Assert.ThrowsAny<OperationCanceledException>(() =>
                CrystalReport.Search(directory, cancellationToken: new CancellationToken(true)));
        } finally {
            Directory.Delete(directory, recursive: true);
        }
    }
}
