using System.Globalization;
using OfficeIMO.Excel;
using OfficeIMO.Excel.OpenDocument;
using OfficeIMO.Pdf;
using OfficeIMO.Project;
using OfficeIMO.Tool.Agent;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tool.Tests;

public sealed class ConvertCultureTests : IDisposable {
    private readonly string _directory = Directory.CreateDirectory(
        Path.Combine(Path.GetTempPath(), "officeimo-convert-culture-" + Guid.NewGuid().ToString("N"))).FullName;

    public void Dispose() => Directory.Delete(_directory, recursive: true);

    [Fact]
    public async Task ValuesFollowTheChosenCulture() {
        string xlsx = CreateWorkbook(), ods = At("budget.ods");
        using (var workbook = ExcelDocument.Load(xlsx)) workbook.SaveAsOds(ods);

        Assert.Contains("1234,5", PdfText(await ConvertAsync(xlsx, "xlsx.pdf", "pl-PL")));
        Assert.Contains("1234,5", PdfText(await ConvertAsync(ods, "ods.pdf", "de-DE")));
        Assert.Contains("1234,5", File.ReadAllText(await ConvertAsync(xlsx, "budget.csv", "de-DE")));

        string schedule = At("plan.xml");
        using (var project = ProjectDocument.Create()) {
            project.Calendar = project.Calendars.AddStandardWorkingWeek();
            project.Settings.StartDate = new DateTime(2026, 10, 5, 8, 0, 0);
            project.Tasks.Add("Build").Duration = ProjectDuration.WorkingDays(2);
            project.Recalculate();
            project.Save(schedule);
        }
        string plan = await ConvertAsync(schedule, "plan.mpp", null);
        string start = new DateTime(2026, 10, 5).ToString("d", CultureInfo.GetCultureInfo("pl-PL"));
        Assert.Contains(start, File.ReadAllText(await ConvertAsync(plan, "plan.html", "pl-PL")));
    }

    [Fact]
    public async Task CsvValuesAreReadWithTheChosenCulture() {
        string csv = At("people.csv");
        File.WriteAllText(csv, "Name;Amount\nAlpha;1234,5\n");
        using var workbook = ExcelDocument.Load(await ConvertAsync(csv, "people.xlsx", "pl-PL"));
        Assert.Equal(1234.5, workbook.Sheets[0].Cell(2, 2).GetValue<double>());
    }

    [Theory]
    [InlineData("budget.xlsx", "budget.pdf", "pl-XQ", "Unknown culture 'pl-XQ'")]
    [InlineData("letter.docx", "letter.pdf", "pl-PL", "docx-pdf")]
    [InlineData("letter.docx", "letter.odt", "pl-PL", "docx-odt")]
    [InlineData("budget.xlsx", "budget.md", "pl-PL", "Reader")]
    [InlineData("budget.numbers", "budget.xlsx", "pl-PL", "typed values")]
    public async Task UnknownCulturesAndUnsuitableRoutesAreUsageErrors(string source, string target, string culture, string message) {
        CreateWorkbook();
        using (var document = WordDocument.Create()) { document.AddParagraph("Stored text"); document.Save(At("letter.docx")); }

        using var error = new StringWriter();
        int exit = await OfficeImoToolApp.RunAsync(["convert", At(source), "--output", At("out-" + target), "--culture", culture], Stream.Null, Stream.Null, error);

        Assert.Equal((int)OfficeImoToolExitCode.Usage, exit);
        Assert.Contains(message, error.ToString(), StringComparison.Ordinal);
        Assert.False(File.Exists(At("out-" + target)));
    }

    [Fact]
    public async Task ConvertToolAcceptsACulture() {
        var service = new OfficeImoAgentService();
        string xlsx = CreateWorkbook();
        AgentConvertResult result = await service.ConvertAsync(xlsx, At("agent.pdf"), culture: "de-DE");
        Assert.True(result.Workflow?.Succeeded, result.Workflow?.Summary);
        Assert.Contains("1234,5", PdfText(At("agent.pdf")));
        await Assert.ThrowsAsync<AgentUsageException>(() => service.ConvertAsync(xlsx, At("unknown.pdf"), culture: "pl-XQ"));
    }

    private string At(string name) => Path.Combine(_directory, name);

    private string CreateWorkbook() {
        using var workbook = ExcelDocument.Create();
        ExcelSheet sheet = workbook.AddSheet("Data");
        sheet.Cell(1, 1).Value("Amount");
        sheet.Cell(2, 1).Value(1234.5);
        workbook.Save(At("budget.xlsx"));
        return At("budget.xlsx");
    }

    private async Task<string> ConvertAsync(string input, string output, string? culture) {
        using var error = new StringWriter();
        string[] arguments = ["convert", input, At(output)];
        int exit = await OfficeImoToolApp.RunAsync(culture == null ? arguments : [.. arguments, "--culture", culture], Stream.Null, Stream.Null, error);
        Assert.True(exit == (int)OfficeImoToolExitCode.Success, error.ToString());
        return At(output);
    }

    private static string PdfText(string path) {
        using var pdf = PdfDocument.Load(path);
        return pdf.Read().Text;
    }
}
