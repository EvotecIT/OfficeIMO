using System.Data;
using System.Globalization;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Model;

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
            basis.Choices.Select(choice => (Assert.IsType<string>(choice.Value), choice.Label)));

        var definition = new ReportDefinition("Crystal-Classic-Records", [program.Dataset], [], CultureInfo.InvariantCulture,
            parameters: program.Parameters);
        var plan = definition.Compile(ReportOutputs.DataJson);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(short));
        rows.Columns.Add("Items.Label", typeof(string));
        rows.Rows.Add((short)7, "Due");
        rows.Rows.Add((short)8, "Document");
        var options = new ReportRunOptions { Data = { [program.Dataset.Name] = rows } };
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
        int sizeAdjustment = 0, string? promptAlias = null, bool displaysDescriptions = false) {
        byte[] values = choices.SelectMany(choice => Dword(choice.Value.Length + 1 + sizeAdjustment).Concat(Name(choice.Value))).ToArray();
        string prompt = promptAlias ?? name;
        byte[] parameter = Record(0x007a, Record(0x0071, Name(name), [11, 0, 255, 0, 0, 0, 1, 0, 0, 1, 255, 254]),
            Word(identifier), Name(prompt), Word(0), Reference(string.Empty, 0, 0xffff), [11], Word(choices.Length), values,
            Word(0), [64, 239, 255, 192, .. new byte[12]], [0, 0, 0, 1, 0], Enumerable.Repeat(byte.MaxValue, 32).ToArray(),
            [command ? (byte)2 : (byte)0, 0, 0, 0, choices.Length == 0 ? (byte)0 : (byte)1, 0, 0, 0, 1, .. new byte[8]],
            Name(prompt), [0, 0, 0, 0, displaysDescriptions ? (byte)1 : (byte)0, 0, 0, 0],
            choices.SelectMany(choice => Name(choice.Label)).ToArray(), [0], Name(string.Empty),
            Name("crobj://{11111111-2222-2222-2222-222222222222}"), new byte[4]);
        parameter[3] = 1;
        return parameter;
    }
}
