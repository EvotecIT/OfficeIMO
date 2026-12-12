using System.Data;
using System.Globalization;
using System.Xml.Linq;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Model;
using OfficeIMO.Reporting.Rdl;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    [Fact]
    public void CrystalTextChoicesValidateValuesAndPreserveRootCommandBindings() {
        byte[] parameters = [
            .. TextParameter("Posting basis", 4, command: false, choices: [("Due", "Due date"), ("Document", "Document date")],
                promptAlias: "Date to age by"),
            .. TextParameter("Account", 5, command: true, choices: []),
            .. TextParameter("Include history", 6, command: true, choices: [("N", "No"), ("Y", "Yes")], displaysDescriptions: true),
            .. LanguageParameter("Branch", 7, command: true)
        ];
        byte[] selection = Record(0x0077, Record(0x0076,
            Record(0x0071, Name("Record Selection"), [8, 0, 2, 0, 0, 0, 1, 0, 0, 0, 0, 2]),
            Word(2), Reference("Items.Label", 0, 1), Reference("?Posting basis", 5, 1),
            FormulaSource("{Items.Label} = {?Posting basis}"), [1], [0, 0, 1, .. new byte[16]]), new byte[4]);
        var program = Compile(DeclarativeDefinition(additionalParameter: parameters, recordSelection: selection), promptLength: 16);
        Assert.Equal(new[] { 5, 6, 7 }, program.ParameterBindings.Where(binding => binding.IsCommand).Select(binding => binding.Identifier));
        var basis = Assert.Single(program.Parameters, parameter => parameter.Name == "Posting basis");
        Assert.Equal(new[] { ("Due", "Due date"), ("Document", "Document date") },
            basis.GetChoices().Select(choice => (Assert.IsType<string>(choice.Value), choice.Label)));

        var definition = new ReportDefinition("Crystal-Classic-Records", [program.Dataset], [], CultureInfo.InvariantCulture,
            parameters: program.Parameters);
        var plan = definition.Compile(ReportOutputs.DataJson);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(short));
        rows.Columns.Add("Items.Label", typeof(string));
        rows.Rows.Add((short)7, "Due");
        rows.Rows.Add((short)8, "Document");
        var options = new ReportRunOptions { Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { [program.Dataset.Name] = rows } };
        options.Parameters.Set("LanguageCode", 11);
        options.Parameters.Set("Posting basis", "Due");
        options.Parameters.Set("Account", "BP1");
        options.Parameters.Set("Include history", "Y");
        options.Parameters.Set("Branch", 3);
        Assert.Equal((short)7, Assert.Single(Assert.Single(plan.Prepare(options).Run().Tables).Rows.Cast<DataRow>())["Items.Code"]);
        options.Parameters.Set("Posting basis", "Document");
        Assert.Equal((short)8, Assert.Single(Assert.Single(plan.Prepare(options).Run().Tables).Rows.Cast<DataRow>())["Items.Code"]);
        foreach (string invalid in new[] { "Document date", "document", "" }) {
            options.Parameters.Set("Posting basis", invalid);
            var failure = Assert.Throws<ReportException>(() => plan.Prepare(options));
            Assert.Equal("REPORT_PARAMETER_RANGE", failure.Code);
            Assert.Equal("Posting basis", failure.Location);
        }
    }

    [Fact]
    public void CrystalWildcardSelectionExportsItsBlankFallbackAndLiteralPatternCharacters() {
        const string parameter = "Search text";
        const string field = "Items.Label";
        byte[] source = Record(0x0077, Record(0x0076,
            Record(0x0071, Name("Record Selection"), [8, 0, 2, 0, 0, 0, 1, 0, 0, 0, 0, 2]),
            Word(2), Reference(field, 0, 1), Reference("?" + parameter, 5, 1),
            FormulaSource("if {?Search text} = \"\" then true else {Items.Label} like \"*\" + {?Search text} + \"*\""),
            [1], [0, 0, 1, .. new byte[16]]), new byte[4]);
        var program = Compile(DeclarativeDefinition(additionalParameter: TextParameter(parameter, 4, command: false, choices: []),
            recordSelection: source), promptLength: 16);
        var detail = new ReportPositionedBandItem(new ReportRectangle(0, 0, 0, 20), [
            new ReportTextItem(new ReportRectangle(0, 0, 180, 15), [new CrystalStaticExpression("Description", field)], 10)
        ], detailDataset: program.Dataset.Name);
        var definition = new ReportDefinition(ReportDefinition.CrystalPositionedProfile, [program.Dataset], [
            new ReportSection(220, 320, 12, 12, 12, 12, 20, [detail], new ReportPageBands([], [], []))
        ], CultureInfo.GetCultureInfo("en-US"), parameters: program.Parameters);

        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(short));
        rows.Columns.Add("Items.Label", typeof(string));
        rows.Rows.Add((short)1, "ab");
        rows.Rows.Add((short)2, "AB");
        rows.Rows.Add((short)3, "a#b");
        rows.Rows.Add((short)4, "a4b");
        rows.Rows.Add((short)5, DBNull.Value);
        rows.Rows.Add((short)6, "a💡b");
        rows.Rows.Add((short)7, "a[b");
        rows.Rows.Add((short)8, "a]b");
        rows.Rows.Add((short)9, "a\uFF0Ab");
        rows.Rows.Add((short)10, "a\uFF1Fb");
        rows.Rows.Add((short)11, "a\uFF03b");
        rows.Rows.Add((short)12, "a\uFF3Bb");
        var options = new ReportRunOptions { Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { [program.Dataset.Name] = rows } };
        options.Parameters.Set("LanguageCode", 11d);
        var plan = definition.Compile(ReportOutputs.DataJson);
        foreach (var (pattern, expected) in new (string Pattern, short[] Rows)[] {
            ("", [1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12]), ("ab", [1, 2]), ("aB", [1, 2]),
            ("a?b", [3, 4, 7, 8, 9, 10, 11, 12]), ("a??b", [6]), ("#", [3]), ("[", [7]),
            ("a\uFF0Ab", [9]), ("a\uFF1Fb", [10]), ("\uFF03", [11]), ("\uFF3B", [12])
        }) {
            options.Parameters.Set(parameter, pattern);
            Assert.Equal(expected, Assert.Single(plan.Prepare(options).Run().Tables).Rows.Cast<DataRow>()
                .Select(row => (short)row["Items.Code"]));
        }

        using var rdl = new MemoryStream();
        var conversion = RdlReport.Save(definition, rdl, OfficeConversionLossPolicy.Allow);
        Assert.Contains(conversion.Diagnostics, item =>
            item.Code == "RDL_EXPORT_CRYSTAL_WILDCARD_LIMITS" && item.LossKind == OfficeConversionLossKind.Omission);
        XNamespace ns = "http://schemas.microsoft.com/sqlserver/reporting/2016/01/reportdefinition";
        var xml = XDocument.Load(rdl);
        var prompt = Assert.Single(xml.Descendants(ns + "ReportParameter"), item => item.Element(ns + "Prompt")?.Value == parameter);
        Assert.Equal("true", prompt.Element(ns + "AllowBlank")?.Value);
        Assert.Equal("=If(CStr(Parameters!Search_text.Value).Length = 0, True, If(IsNothing(Fields!Items_Label.Value), False, CStr(Fields!Items_Label.Value).ToUpperInvariant() Like (\"*\" & CStr(Parameters!Search_text.Value)" +
            ".Replace(\"[\", \"[[]\").Replace(\"#\", \"[#]\").Replace(\"\uFF0A\", \"[\uFF0A]\").Replace(\"\uFF1F\", \"[\uFF1F]\")" +
            ".Replace(\"\uFF03\", \"[\uFF03]\").Replace(\"\uFF3B\", \"[\uFF3B]\") & \"*\").ToUpperInvariant()))",
            Assert.Single(xml.Descendants(ns + "FilterExpression")).Value);
    }

    [Fact]
    public void CrystalRejectsInconsistentAndDuplicateTextChoices() {
        var malformed = TextParameter("Basis", 4, command: false, choices: [("Due", "Due date")], sizeAdjustment: 1);
        var duplicate = TextParameter("Basis", 4, command: false, choices: [("Due", "Due date"), ("Due", "Due again")]);
        foreach (var (wire, expected) in new[] { (malformed, "Text parameter choice length"), (duplicate, "Duplicate parameter choice") }) {
            var error = Assert.Throws<ReportException>(() => Compile(DeclarativeDefinition(additionalParameter: wire), promptLength: 16));
            Assert.Equal("CRYSTAL_DATA_UNSUPPORTED", error.Code);
            Assert.Contains(expected, error.Message);
        }
    }

    private static byte[] TextParameter(string name, int identifier, bool command, (string Value, string Label)[] choices,
        int sizeAdjustment = 0, string? promptAlias = null, bool displaysDescriptions = false, bool scalarText = false) {
        byte[] values = choices.SelectMany(choice => Dword(choice.Value.Length + 1 + sizeAdjustment).Concat(Name(choice.Value))).ToArray();
        string prompt = promptAlias ?? name;
        byte[] parameter = Record(0x007a, Record(0x0071, Name(name), [11, 0, 255, 0, 0, 0, 1, 0, 0, 1, 255, 254]),
            Word(identifier), Name(prompt), Word(0), Reference(string.Empty, 0, 0xffff), [11], Word(choices.Length), values,
            Word(0), [64, 239, 255, 192, .. new byte[12]], [0, 0, 0, 1, 0], Enumerable.Repeat(byte.MaxValue, 32).ToArray(),
            [command ? (byte)2 : (byte)0, 0, 0, 0, choices.Length == 0 ? (byte)0 : (byte)1, 0, 0, 0, 1, .. new byte[8]],
            Name(prompt), [0, 0, 0, 0, displaysDescriptions ? (byte)1 : (byte)0, scalarText ? (byte)1 : (byte)0, 0, 0],
            choices.SelectMany(choice => Name(choice.Label)).ToArray(), [0], Name(string.Empty),
            Name("crobj://{11111111-2222-2222-2222-222222222222}"), new byte[4]);
        parameter[3] = 1;
        return parameter;
    }
}
