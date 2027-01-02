using System.Data;
using System.Globalization;
using System.Xml.Linq;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Model;
using OfficeIMO.Reporting.Rdl;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    private const string ScopeClaims = "Accounts.Claims";

    [Theory]
    [InlineData(typeof(int), false)]
    [InlineData(typeof(double), false)]
    [InlineData(typeof(string), false)]
    [InlineData(typeof(int), true)]
    public void NativeSummaryFormulasUseSelectedGroupAndReportCountsInTheSameFooter(Type identifierType, bool percentFunction) {
        var report = ReadScopedSummaryReport(percentFunction: percentFunction, identifierType: identifierType == typeof(int) ? CrystalSavedFieldType.Int32
            : identifierType == typeof(double) ? CrystalSavedFieldType.Number : CrystalSavedFieldType.String);
        using var rows = ScopeSummaryRows();
        rows.Columns[SummaryIdentifier]!.DataType = identifierType;
        object first = identifierType == typeof(int) ? 10 : identifierType == typeof(double) ? 10.25 : "same";
        rows.Rows.Add("A", first, 55, "Live");
        rows.Rows.Add("A", identifierType == typeof(int) ? 20 : first, 45, "Live");
        rows.Rows.Add("A", DBNull.Value, DBNull.Value, "Live");
        rows.Rows.Add("B", 30, 99, "Live");
        rows.Rows.Add("B", 40, 1000, "Skip");

        var result = report.Compile(ReportOutputs.Pdf | ReportOutputs.Xml).Prepare(new ReportData {
            Tables = { ["Records"] = rows },
            Culture = CultureInfo.GetCultureInfo("en-US")
        }).Run();
        Assert.Equal(new[] { "66.7%", "High claims", "33.3%", "Standard claims" },
            Assert.Single(result.Pages).Items.OfType<PlacedReportText>().Select(text => text.ScalarValue));
        using var data = new MemoryStream();
        result.SaveAsDataXml(data);
        data.Position = 0;
        var groups = XDocument.Load(data).Descendants("Group").ToArray();
        var claims = groups.Select(group => Summary(group, ScopeClaims)).ToArray();
        Assert.Equal(new[] { 100d, 99d }, claims.Select(value => (double)value));
        Assert.All(claims, value => Assert.Equal("double", (string?)value.Attribute("type")));
        Assert.Equal(new[] { -25d, 48.5d }, groups.Select(group => (double)Summary(group, "@Target")));

        using var rdl = new MemoryStream();
        ReportResultExports.SaveRdl(report, rdl, OfficeLossPolicy.Report);
        var root = XDocument.Load(rdl).Root!;
        XNamespace ns = root.Name.Namespace;
        var group = Assert.Single(root.Descendants(ns + "Group"), group => group.Element(ns + "GroupExpressions") is not null);
        string groupName = group.Attribute("Name")!.Value;
        var values = root.Descendants(ns + "TextRun").Elements(ns + "Value").Select(value => value.Value).ToArray();
        string share = Assert.Single(values, value => value.Contains("Count(Fields!Accounts_Identifier.Value"));
        Assert.Contains($"Count(Fields!Accounts_Identifier.Value, \"{groupName}\")", share);
        Assert.Contains("Count(Fields!Accounts_Identifier.Value, \"Records\")", share);
        Assert.Contains("\"N1\"", share);
        string note = Assert.Single(values, value => value.Contains("High claims"));
        Assert.Contains("CDbl(Fields!Accounts_Claims.Value)", note);
        Assert.Contains($", \"{groupName}\")", note);

        static XElement Summary(XElement group, string field) =>
            Assert.Single(group.Descendants("Summary"), summary => (string?)summary.Attribute("field") == field);
    }

    [Theory]
    [InlineData(true, false, "Scoped formula group field")]
    [InlineData(false, true, "Ambiguous scoped formula summary")]
    public void NativeSummaryFormulasRejectConflictingSourceAndDirectoryBindings(bool wrongGroup, bool repeatedOrdinal, string reason) {
        var failure = Assert.Throws<ReportException>(() => ReadScopedSummaryReport(wrongGroup, repeatedOrdinal));
        Assert.Equal("CRYSTAL_DATA_UNSUPPORTED", failure.Code);
        Assert.Contains(reason, failure.Message);
    }

    [Fact]
    public void NativeIIfEvaluatesTheUnselectedArgumentBeforeReturningTheSelectedValue() {
        var report = ReadScopedSummaryReport(eagerDivision: true);
        using var rows = ScopeSummaryRows();
        rows.Rows.Add("A", 10, 100, "Live");
        var prepared = report.Compile(ReportOutputs.Pdf).Prepare(new ReportData { Tables = { ["Records"] = rows } });
        var failure = Assert.Throws<ReportException>(() => prepared.Run());
        Assert.Equal("CRYSTAL_FORMULA_DIVIDE_BY_ZERO", failure.Code);
        Assert.Equal("Note", failure.Location);
    }

    private static DataTable ScopeSummaryRows() {
        var rows = new DataTable();
        rows.Columns.Add(GroupField, typeof(string));
        rows.Columns.Add(SummaryIdentifier, typeof(int));
        rows.Columns.Add(ScopeClaims, typeof(int));
        rows.Columns.Add(SummaryStatus, typeof(string));
        return rows;
    }

    [Fact]
    public void MixedGroupSummaryReadsTheGroupRecordAndSelectedTotal() {
        var definition = ReadScopedSummaryReport(mixed: true);
        using var rows = ScopeSummaryRows();
        rows.Rows.Add("A", 10, 55, "Live");
        rows.Rows.Add("A", 20, 45, "Live");
        rows.Rows.Add("B", 30, 99, "Live");
        rows.Rows.Add("B", 40, 1000, "Skip");
        var result = definition.Compile(ReportOutputs.Pdf).Prepare(new ReportData {
            Tables = { ["Records"] = rows },
            Culture = CultureInfo.GetCultureInfo("en-US")
        }).Run();
        Assert.Equal(new[] { "66.7%", "A 100.00", "33.3%", "B 99.00" },
            Assert.Single(result.Pages).Items.OfType<PlacedReportText>().Select(text => text.ScalarValue));
    }

    [Theory]
    [InlineData(2, "Ready", true)]
    [InlineData(3, "Ready", false)]
    [InlineData(2, "Waiting", false)]
    [InlineData(1, "All", true)]
    public void FooterVisibilityCombinesTheGroupCountWithItsLastSelectedText(int minimum, string status, bool visible) {
        var definition = FooterCountDefinition(GroupField);
        using var rows = definition.CreateDataTable("Records");
        rows.Rows.Add("East", "Waiting");
        rows.Rows.Add("East", DBNull.Value);
        rows.Rows.Add("East", "Ready");
        var options = new ReportData();
        options.Tables["Records"] = rows;
        options.Parameters.Set("Minimum", (double)minimum);
        options.Parameters.Set("Status", status);
        var result = definition.Compile(ReportOutputs.Pdf | ReportOutputs.ExcelData).Prepare(options).Run();
        var labels = result.Pages.SelectMany(page => page.Items.OfType<PlacedReportText>()).Select(text => text.Value);
        Assert.Equal(visible ? new[] { "Totals for East:\t" } : Array.Empty<string>(), labels);
        Assert.Equal(3, Assert.Single(result.Tables).Rows.Count);
    }

    [Fact]
    public void FooterCountCannotBindToADifferentGroup() {
        var definition = FooterCountDefinition("Accounts.Status");
        var error = Assert.Throws<ReportException>(() => definition.Compile(ReportOutputs.Pdf));
        Assert.Equal("CRYSTAL_PRINT_UNSUPPORTED", error.Code);
    }

    [Fact]
    public void GroupOnlyPageFooterSeesTheLastRecordEvenWhenTheGroupFooterIsSuppressed() {
        var definition = FooterCountDefinition(GroupField, footerRecord: true);
        using var rows = definition.CreateDataTable("Records");
        rows.Rows.Add("West", "Waiting");
        rows.Rows.Add("East", "Ready");
        var options = new ReportData();
        options.Tables["Records"] = rows;
        options.Parameters.Set("Minimum", 1d);
        options.Parameters.Set("Status", "Ready");
        var result = definition.Compile(ReportOutputs.Pdf).Prepare(options).Run();
        Assert.Equal(new[] { "Totals for East:\t", "Waiting" },
            Assert.Single(result.Pages).Items.OfType<PlacedReportText>().Select(text => text.Value));
    }

    [Theory]
    [InlineData(7, "CRYSTAL_PRINT_GROUP_ALIGNMENT")]
    [InlineData(8, "CRYSTAL_PRINT_UNSUPPORTED")]
    public void AlternateGroupAlignmentRequiresExplicitLossAcceptance(byte secondary, string diagnostic) {
        byte[] calculated = Record(0x0077, Record(0x0076,
            Record(0x0071, Name("Quantity"), [6, 0, 8, 0, 0, 0, 1, 0, 0, 0, 0, 8]),
            Word(1), Reference("Count of " + SummaryIdentifier, 2, 0),
            FormulaSource("Count ({" + SummaryIdentifier + "}, {" + GroupField + "}) * 0.85"),
            [0, 0, 0, 1, 0, 1, .. new byte[14]]), new byte[4]);
        byte[] format = Record(0x00f8, Word(0), [1], Word(1), Word(1), Word(2), [9, 0], Word(0),
            [0], Name(","), Name("."), Name(string.Empty), Word(0), new byte[4], Name("<Default Format>"));
        var report = ReadGroupCaption(inHeader: false, producerMajor: 14,
            footerObject: StandaloneGroupName("@Quantity", 1, 6, format, alignment: 2, secondaryAlignment: secondary),
            extraProgram: [.. Field("Identifier", CrystalSavedFieldType.Int32), .. calculated,
                .. NativeRecordSummary(6, SummaryIdentifier, 1, 4, 4, 1)]);
        Assert.Equal(diagnostic, Assert.Throws<ReportException>(() => report.Compile(ReportOutputs.Pdf)).Code);
        if (secondary != 7) {
            Assert.Throws<ReportException>(() => report.Compile(ReportOutputs.Pdf, OfficeLossPolicy.Report));
            return;
        }
        using var rows = report.CreateDataTable("Records");
        rows.Rows.Add("East", 21);
        rows.Rows.Add("East", 22);
        var options = new ReportData { Culture = CultureInfo.InvariantCulture };
        options.Tables["Records"] = rows;
        var plan = report.Compile(ReportOutputs.Pdf | ReportOutputs.ExcelData, OfficeLossPolicy.Report);
        Assert.Equal(diagnostic, Assert.Single(plan.Diagnostics).Code);
        var result = plan.Prepare(options).Run();
        Assert.Equal(diagnostic, Assert.Single(result.LossesFor(ReportOutputs.Pdf)).Code);
        Assert.Empty(result.LossesFor(ReportOutputs.ExcelData));
        var page = Assert.Single(result.Pages);
        var label = Assert.Single(page.Items.OfType<PlacedReportText>());
        Assert.Equal(("1.70", ReportTextAlignment.Center), (label.Value, label.Alignment));
        using var rdl = new MemoryStream();
        var conversion = ReportResultExports.SaveRdl(report, rdl, OfficeLossPolicy.Report);
        Assert.Contains(conversion.Diagnostics, issue => issue.Code == diagnostic);
    }

    private static ReportDocument FooterCountDefinition(string key, bool footerRecord = false) {
        const string field = "Accounts.Status";
        byte[] predicate = [
            .. LanguageParameter("Minimum", 0, compactScalar: true),
            .. TextParameter("Status", 1, false, []),
            .. Record(0x0077, Record(0x0076,
                Record(0x0071, Name("Section_Visibility"), [8, 0, 2, 0, 0, 0, 1, 0, 0, 0, 0, 2]),
                Word(4), Reference("?Minimum", 5, 0), Reference("Count of " + field, 2, 0),
                Reference("?Status", 5, 1), Reference(field, 0, 1),
                FormulaSource("{?Minimum} > Count ({Accounts.Status}, {" + key +
                    "}) or (({?Status} <> {Accounts.Status}) and {?Status} <> 'All')"),
                [6, 22, 0, 1, 0, 1, .. new byte[5], 1, .. new byte[8]]), new byte[4])
        ];
        return ReadGroupCaption(inHeader: false, producerMajor: 14, footerPredicate: predicate, footerRecord: footerRecord,
            extraProgram: [.. Field("Status", CrystalSavedFieldType.String), .. NativeRecordSummary(6, field, 1, 4, 4, 1)]);
    }

    private static ReportDocument ReadScopedSummaryReport(bool wrongGroup = false, bool repeatedOrdinal = false,
        bool eagerDivision = false, bool mixed = false, CrystalSavedFieldType identifierType = CrystalSavedFieldType.Int32,
        bool percentFunction = false) {
        const string countName = "Count of " + SummaryIdentifier;
        string identifier = "{" + SummaryIdentifier + "}";
        string grouping = "{" + (wrongGroup ? SummaryStatus : GroupField) + "}";
        string ratio = percentFunction ? $"PercentOfCount({identifier}, {grouping})"
            : $"100 * Count({identifier}, {grouping}) / Count({identifier})";
        string share = $"ToText({ratio}, 1) & \"%\"";
        string claims = $"Sum({{{ScopeClaims}}}, {{{GroupField}}})";
        string note = eagerDivision
            ? $"IIf({claims} >= 100, \"High claims\", ToText(1 / ({claims} - 100), 1))"
            : $"IIf(({claims}) / 2 >= 50, \"High claims\", \"Standard claims\")";
        return ReadGroupCaption(inHeader: false, producerMajor: 14,
            footerObjects: [StandaloneGroupName("@Share", 1, 6), StandaloneGroupName("@Note", 1, 7, left: 1700)],
            recordSelection: Formula("Record Selection", 1, "{" + SummaryStatus + "} = \"Live\"",
                dependency: Reference(SummaryStatus, 0, 3), flags: [0, 0, 1, .. new byte[7], 1, .. new byte[8]]),
            extraProgram: [.. Field("Identifier", identifierType),
                .. Field("Claims", CrystalSavedFieldType.Int32), .. Field("Status", CrystalSavedFieldType.String),
                .. ScopedFormula("Share", share, Reference(countName, 2, 0), Reference(countName, 2, repeatedOrdinal ? 0 : 1)),
                .. mixed
                    ? ScopedFormula("Note", $"{{{GroupField}}} + ' ' + ToText({claims})",
                        Reference(GroupField, 0, 0), Reference("Sum of " + ScopeClaims, 2, 2))
                    : ScopedFormula("Note", note, Reference("Sum of " + ScopeClaims, 2, 2)),
                .. Calculated("Target", $"{{{ScopeClaims}}} * 3 / 2 - 100", CrystalSavedFieldType.Number,
                    hasFormula: false, hasField: true, [Reference(ScopeClaims, 0, 2)]),
                .. NativeRecordSummary(6, SummaryIdentifier, 1, 4, 4, 1),
                .. NativeRecordSummary(6, SummaryIdentifier, 1, 4, 4, 0),
                .. NativeRecordSummary(0, ScopeClaims, 2, 6, 8, 1),
                .. NativeRecordSummary(1, "@Target", 8, 6, 8, 1, pool: 1)]);

        byte[] ScopedFormula(string name, string expression, params byte[][] references) =>
            Record(0x0077, Record(0x0076,
                Record(0x0071, Name(name), [(byte)CrystalSavedFieldType.String], Word(80), Dword(1), [0], Dword(160)),
                Word(references.Length), references.SelectMany(reference => reference).ToArray(), FormulaSource(expression),
                [0, 0, 0, 1, 0, 1, .. new byte[5], mixed && name == "Note" ? (byte)1 : (byte)0, .. new byte[8]]), new byte[4]);

    }
}
