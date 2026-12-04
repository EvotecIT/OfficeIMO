using System.Data;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Exchange;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void NativeFooterLinksKeepCanonicalChildParametersAndResolveVisibleChildrenOnce(bool additionalRootCommand) {
        var plan = ReadLinkedFooters("Language", additionalRootCommand);
        Assert.All(plan.Children, child => Assert.Equal(ReportBandKind.ReportFooter, child.Site.Band));
        Assert.Equal(new[] { "RegisterLanguage", "CardLanguage" }, plan.Children.Select(child => Assert.Single(child.Links).ChildParameter));
        var copy = CrystalReportImport.ReadLinkedDataExchange(ReportLinkedDataExchange.Write(plan));
        using var parent = new DataTable();
        parent.Columns.Add("Totals.Register", typeof(double));
        parent.Columns.Add("Totals.Card", typeof(double));
        parent.Rows.Add(18.5d, 0d);
        parent.Rows.Add(0d, 32.25d);
        var options = new ReportRunOptions { Data = { ["Records"] = parent } };
        options.Parameters.Set("Language", 9);
        if (additionalRootCommand) options.Parameters.Set("Resource", "Runtime source");
        using var childRows = new DataTable();
        childRows.Columns.Add("Amount", typeof(double));
        childRows.Columns.Add("Code", typeof(short));
        childRows.Rows.Add(32.25d, (short)-7);
        var requests = new List<ReportSubreportDataRequest>();
        DataTable Resolve(ReportSubreportDataRequest request, CancellationToken token) {
            requests.Add(request);
            return childRows;
        }

        using var result = Assert.Single(copy.ResolveReportFooters(options, Resolve, default));
        var request = Assert.Single(requests);
        Assert.Equal("CardTotals", request.Site.SectionName);
        Assert.Null(request.PageNumber);
        Assert.Null(request.DetailRowIndex);
        Assert.Equal(new KeyValuePair<string, object>("CardLanguage", 9d), Assert.Single(request.Parameters));
        Assert.Equal(typeof(short), request.Columns["Code"]);
        var row = Assert.Single(result.Rows.Rows.Cast<DataRow>());
        Assert.Equal(32.25d, row["Amount"]);
        Assert.Equal((short)-7, Assert.IsType<short>(row["Code"]));
        Assert.Equal("REPORT_SUBREPORT_SCOPE", Assert.Throws<ReportException>(() => copy.ResolvePageHeaders(options, 1, Resolve, default)).Code);
    }

    [Fact]
    public void FooterAliasMustMatchTheLinkedParentDeclaration() {
        var failure = Assert.Throws<ReportException>(() => ReadLinkedFooters("UnrelatedLanguage"));
        Assert.Equal("CRYSTAL_SUBREPORT_UNSUPPORTED", failure.Code);
        Assert.Contains("alias", failure.Message);
    }

    [Theory]
    [InlineData(",\"suppressSource\":\"{Totals.Register}=0\"", "")]
    [InlineData("\"parentParameter\":\"Language\",\"childParameter\":\"RegisterLanguage\",\"sourceLanguage\":\"Crystal\",\"sourceText\":\"?Language\"",
        "\"parentField\":\"Totals.Register\",\"childParameter\":\"RegisterLanguage\",\"sourceLanguage\":\"Crystal\",\"sourceText\":\"Totals.Register\"")]
    public void FooterExchangeRejectsMissingSuppressionOrALinkOutsideItsParameterScope(string before, string after) {
        string document = ReportLinkedDataExchange.Write(ReadLinkedFooters("Language"));
        string altered = document.Replace(before, after);
        Assert.NotEqual(document, altered);

        Assert.Equal("REPORT_EXCHANGE_INVALID", Assert.Throws<ReportException>(() =>
            CrystalReportImport.ReadLinkedDataExchange(altered)).Code);
    }

    private static ReportLinkedDataPlan ReadLinkedFooters(string firstAlias, bool additionalRootCommand = false) {
        byte[] report = [
            .. LinkedNumberField("Register"), .. LinkedNumberField("Card"),
            .. LanguageParameter("Language", 6),
            .. (additionalRootCommand ? TextParameter("Resource", 7, command: true, choices: []) : []),
            .. FooterVisibilityFormula("Register", 0), .. FooterVisibilityFormula("Card", 1),
            .. LinkedFooterSection("RegisterTotals", 1, 21, 0), .. LinkedFooterSection("CardTotals", 2, 22, 1)
        ];
        return CrystalSubreportReader.ReadLinkedData(report,
            id => id == 1 ? FooterChild("Register", 21, firstAlias) : FooterChild("Card", 22, "Language"), new OfficeLegacyImportLimits(), default);
    }

    private static byte[] LinkedNumberField(string name) =>
        Record(0x0073, Record(0x0072, Record(0x0071, Name(name), [6])));

    private static byte[] FooterVisibilityFormula(string field, int ordinal) => Record(0x0077,
        Record(0x0076, Record(0x0071, Name("Section_Visibility"), [8, 0, 2, 0, 0, 0, 1, 0, 0, 0, 0, 2]),
            Word(1), Reference("Totals." + field, 0, ordinal), FormulaSource($"{{Totals.{field}}}=0"),
            [6, 22, 0, 1, .. new byte[16]]), new byte[4]);

    private static byte[] FooterChild(string name, int parameterId, string alias) => [
        .. Record(0x0064, Word(12), new byte[5], Name(name)), .. LinkedNumberField("Amount"),
        .. (name == "Card" ? Record(0x0073, Record(0x0072, Record(0x0071, Name("Code"), [2]))) : []),
        .. LanguageParameter(name + "Language", parameterId, storedName: alias)
    ];

    private static byte[] LinkedFooterSection(string name, int childId, int parameterId, int conditionOrdinal) => [
        .. Record(0x008f, Record(0x008c, Dword(240), Word(0), Word(1), Name(name))),
        .. Record(0x00ff,
            Record(0x00fe, [2, 0, 0, 0, 1, 0, 0, 0, 1, 0, 0, 0, 0, 0, 1, .. new byte[8], 255, 255, 255, 255,
                0, 1, .. new byte[9], 1, .. new byte[14]]),
            Reference("@Section_Visibility", 1, conditionOrdinal), FooterUnsetReferences(13)),
        .. Record(0x00a3, Record(0x009e, new byte[16], Name(name + "Child")), Dword(childId),
            [0, 1, 0, 0, 0, 0, 0, 1, 0, 0, 255, 255, 0, 0, 0, 1, 0, 0, 255, 255, 0, 0]),
        .. Record(0x00be),
        .. Record(0x00fd, Record(0x00fc, [0, 1, 1, 6, 0, 1, 0, 0, 0, 1, 0, 0, 0, 1, 0, 0, 0, 0, 1, 0, 0, 0, 0, 0, 0,
            1, 0, 0, 0, 0, 0, 0, 0, 0, 1, 0, 6, 0, 0, 0, 0, 0, 0]), FooterUnsetReferences(14)),
        .. Record(0x00ed, Record(0x00ec), FooterUnsetReferences(11)),
        .. Record(0x0101), .. Record(0x0008), .. Record(0x0102),
        .. Record(0x0104, Record(0x0103, Word(1))),
        .. Record(0x0106, Word(parameterId), Reference("?Language", 5, 0), Word(1)),
        .. Record(0x0105), .. Record(0x00a4), .. Record(0x0090)
    ];

    private static byte[] FooterUnsetReferences(int count) =>
        Enumerable.Range(0, count).SelectMany(_ => Reference(string.Empty, 0, 0xffff)).ToArray();
}
