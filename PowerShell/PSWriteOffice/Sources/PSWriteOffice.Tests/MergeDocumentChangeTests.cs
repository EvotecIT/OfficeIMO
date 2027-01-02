using System.Management.Automation;
using System.Management.Automation.Runspaces;
using OfficeIMO;
using OfficeIMO.Excel;
using OfficeIMO.PowerPoint;
using PSWriteOffice.Cmdlets.Conversion;
using PSWriteOffice.Models;

namespace PSWriteOffice.Tests;

[Collection(PowerShellRunspaceCollection.Name)]
public sealed class MergeDocumentChangeTests : IDisposable {
    private readonly string _folder = Directory.CreateDirectory(Path.Combine(Path.GetTempPath(), Path.GetRandomFileName())).FullName;

    public void Dispose() => Directory.Delete(_folder, true);

    [Fact]
    public void ChangesOfTwoPeopleAreCombinedOrReportedWithTheirPlaces() {
        string ancestor = Workbook("ancestor.xlsx", "one", "two"), local = Workbook("local.xlsx", "mine", "two");
        string incoming = Workbook("incoming.xlsx", "one", "theirs"), rival = Workbook("rival.xlsx", "other", "two");
        string output = Path.Combine(_folder, "merged.xlsx"), refused = Path.Combine(_folder, "refused.xlsx");

        Assert.Equal(output, Assert.IsType<FileInfo>(Assert.Single(Invoke("Merge-OfficeDocumentChange $args[0] $args[1] $args[2] -OutputPath $args[3] -PassThru", ancestor, local, incoming, output)).BaseObject).FullName);
        using (ExcelDocument merged = ExcelDocument.Load(output)) {
            Assert.Equal("mine", merged.Sheets[0].Cell(1, 1).GetValue<string>());
            Assert.Equal("theirs", merged.Sheets[0].Cell(2, 1).GetValue<string>());
        }

        var conflict = Assert.IsType<OfficeMergeConflict>(Assert.Single(Invoke(
            "try { Merge-OfficeDocumentChange $args[0] $args[1] $args[2] -OutputPath $args[3] } catch { $_.TargetObject }", ancestor, local, rival, refused)).BaseObject);
        Assert.EndsWith("!A1", conflict.Location);
        Assert.False(File.Exists(refused));
    }

    [Fact]
    public void PresentationsCanBeCompared() {
        string before = Path.Combine(_folder, "before.pptx"), after = Path.Combine(_folder, "after.pptx");
        using (PowerPointDocument document = PowerPointDocument.Create(before)) {
            document.AddSlide().AddTextBox("Plan");
            document.Save();
        }
        using (PowerPointDocument document = PowerPointDocument.Load(before)) {
            document.Slides[0].TextBoxes.Single().Text = "Result";
            document.Save(after);
        }

        var report = Assert.IsType<OfficeComparisonReport>(Assert.Single(Invoke("Compare-OfficeDocument $args[0] $args[1]", before, after)).BaseObject);
        Assert.False(report.AreEqual);
        var finding = Assert.IsType<PowerPointComparisonFinding>(Assert.Single(report.Differences));
        Assert.Equal(("Plan", "Result"), (finding.SourceText, finding.TargetText));
    }

    private string Workbook(string name, params string[] values) {
        string path = Path.Combine(_folder, name);
        using ExcelDocument document = ExcelDocument.Create(path);
        ExcelSheet sheet = document.AddSheet("Data");
        for (int row = 0; row < values.Length; row++) sheet.Cell(row + 1, 1).Value(values[row]);
        document.Save();
        return path;
    }

    private static PSObject[] Invoke(string script, params object[] arguments) {
        var state = InitialSessionState.CreateDefault();
        state.ImportPSModule(new[] { typeof(MergeOfficeDocumentChangeCommand).Assembly.Location });
        using Runspace runspace = RunspaceFactory.CreateRunspace(state);
        runspace.Open();
        using var shell = PowerShell.Create();
        shell.Runspace = runspace;
        shell.AddScript(script);
        foreach (object argument in arguments) shell.AddArgument(argument);
        PSObject[] result = shell.Invoke().ToArray();
        Assert.True(!shell.HadErrors || script.Contains("catch"), string.Join(Environment.NewLine, shell.Streams.Error));
        return result;
    }
}
