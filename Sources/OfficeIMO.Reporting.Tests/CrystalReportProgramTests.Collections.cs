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
        Assert.Equal(("Changed", "Expression"), (text.Kind, text.Property));

        using var root = SharedNumberReport();
        using var changed = SharedNumberReport("Scaled");
        var nested = Assert.Single(CrystalReport.ReadDefinition(root).Compare(CrystalReport.ReadDefinition(changed)));
        Assert.StartsWith("Report/Subreports[0]/Formulas[", nested.Location, StringComparison.Ordinal);
        Assert.Equal("Expression", nested.Property);

        using var unknown = BlankSectionReport(Record(0x0301, [1, 2, 3]));
        var incomplete = CrystalReport.ReadDefinition(unknown);
        Assert.Equal("Unresolved", Assert.Single(incomplete.Compare(incomplete)).Kind);
        Assert.ThrowsAny<OperationCanceledException>(() => original.Compare(incomplete, new CancellationToken(true)));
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
            Assert.Contains(decl.References, item => item.Kind == "Table" && item.Name == "Items");
            Assert.Contains(decl.References, item => item.Kind == "Field" && item.Name == "Items.Legacy");
            Assert.Contains(decl.References, item => item.Kind == "Parameter" && item.Name == "LanguageCode");
            Assert.Contains(decl.References, item => item.Kind == "Formula" && item.Name == "PriceLabel");
            Assert.NotEmpty(decl.Blockers["Pdf"]);
            Assert.NotEmpty(all.Single(item => item.RelativePath == "Bad.rpt").Blockers["Load"]);

            var filtered = CrystalReport.Search(directory, "liNES.", recurse: true);
            Assert.Equal(8, filtered.Count);
            var matching = Assert.Single(filtered, item => item.References.Count > 0);
            Assert.Equal("Linked.RPT", Path.GetFileName(matching.RelativePath));
            Assert.Contains(matching.References, item => item.Scope == "Report/Subreports[0]" && item.Name == "Lines.Amount");
            Assert.All(CrystalReport.Search(directory, "Hidden", recurse: true), item => Assert.Empty(item.References));
            var nested = CrystalReport.Search(directory, recurse: true);
            var binding = nested.Single(item => Path.GetFileName(item.RelativePath) == "Binding.rpt");
            Assert.Equal(new[] { "All.Rows", "Items" }, binding.References.Where(r => r.Kind == "Table")
                .Select(r => r.Name).OrderBy(n => n, StringComparer.Ordinal));
            Assert.Contains(binding.References, r => r.Kind == "Field" && r.Name == "All.Rows.Line.Amount");
            var sql = nested.Single(item => Path.GetFileName(item.RelativePath) == "Sql.rpt");
            Assert.Equal(new[] { "Accounts", "Items" }, sql.References.Where(r => r.Kind == "Table")
                .Select(r => r.Name).OrderBy(n => n, StringComparer.Ordinal));
            Assert.Contains(sql.References, r => r.Kind == "Field" && r.Name == "Items.End");
            Assert.Contains(sql.References, r => r.Kind == "Field" && r.Name == "Items.Start");
            Assert.Contains(sql.References, r => r.Kind == "Field" && r.Name == "Accounts.Amount");
            var prompt = nested.Single(item => Path.GetFileName(item.RelativePath) == "Choices.rpt");
            Assert.Equal("Regions", Assert.Single(prompt.References, item => item.Kind == "Table").Name);
            Assert.Contains(prompt.References, item => item.Kind == "Field" && item.Name == "Regions.Area.Code");
            var totals = nested.Single(item => Path.GetFileName(item.RelativePath) == "Total.rpt");
            Assert.Equal("Items", Assert.Single(totals.References, item => item.Kind == "Table").Name);
            Assert.DoesNotContain(totals.References, item => item.Name == "Sum of Items.Code");
            Assert.ThrowsAny<OperationCanceledException>(() =>
                CrystalReport.Search(directory, cancellationToken: new CancellationToken(true)));
        } finally {
            Directory.Delete(directory, recursive: true);
        }
    }
}
