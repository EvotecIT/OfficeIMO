using System.Management.Automation;
using System.Management.Automation.Runspaces;
using OfficeIMO.Project;
using OfficeIMO.Pdf;
using PSWriteOffice.Cmdlets.Project;

namespace PSWriteOffice.Tests;

[Collection(PowerShellRunspaceCollection.Name)]
public sealed class WorkflowContractCmdletTests {
    [Fact]
    public void CsvMappedProjectTablesRetainIdentityAndReportWhatTheyOmit() {
        using var runspace = OpenRunspace();
        using var shell = PowerShell.Create();
        shell.Runspace = runspace;
        shell.AddScript("""
            $rows = 'ID,Task,Duration', '7,Design,480', '8,Build,960' | ConvertFrom-Csv
            $table = $rows | ConvertTo-OfficeProjectTable -Kind Tasks -ColumnMap @{ Uid='ID'; Name='Task'; DurationMinutes='Duration' }
            $project = $table | Import-OfficeProjectTable -Name Delivery -StartDate 2026-10-20
            try {
                $tasks = @($project | Get-OfficeProjectTask)
                if ($tasks[0].Uid -ne 7 -or $tasks[1].Uid -ne 8) { throw 'Identities changed' }
                $project | Add-OfficeProjectDependency -Predecessor $tasks[0] -Successor $tasks[1]
                $names = @($project | Get-OfficeProjectTable -Kind Tasks -WarningAction SilentlyContinue | ForEach-Object Name)
                if (($names -join ',') -ne 'Design,Build') { throw "Unexpected rows: $names" }
                $project | Get-OfficeProjectTable
            } finally { $project | Close-OfficeProject }
            """);
        var output = shell.Invoke();
        AssertNoErrors(shell);
        var result = Assert.IsType<ProjectDataExportResult>(Assert.Single(output).BaseObject);
        Assert.Contains(result.Report.Diagnostics, finding => finding.Code == "PROJECT_TABLE_DEPENDENCIES");
        Assert.Contains(shell.Streams.Warning, warning => warning.Message.Contains("links between tasks"));
        var tasks = Assert.Single(result.Tables, table => table.Kind == ProjectDataKind.Tasks);
        Assert.Equal(new[] { "7", "8" }, tasks.Table.Rows.Select(row => row[0]));
        Assert.Equal(new[] { "480", "960" }, tasks.Table.Rows.Select(row => row[7]));
    }

    [Theory]
    [InlineData(".pdf")]
    [InlineData(".html")]
    [InlineData(".docx")]
    [InlineData(".xlsx")]
    [InlineData(".pptx")]
    public void CurrentProjectViewExportsReportsAfterApplyingSchedule(string extension) {
        string path = Path.Combine(Path.GetTempPath(), "officeimo-project-report-" + Guid.NewGuid().ToString("N") + extension);
        using var runspace = OpenRunspace();
        runspace.SessionStateProxy.SetVariable("outputPath", path);
        using var shell = PowerShell.Create();
        shell.Runspace = runspace;
        shell.AddScript("""
            $project = New-OfficeProject -Name Delivery -StartDate '2026-10-20 08:00'
            try {
                $project | Add-OfficeProjectTask -Name Build -DurationDays 2
                $project | Invoke-OfficeProjectSchedule -Apply | Out-Null
                $view = $project | Get-OfficeProjectView -Kind Gantt
                $view | Export-OfficeProjectReport -Path $outputPath -WhatIf
                if (Test-Path -LiteralPath $outputPath) { throw 'WhatIf wrote a report' }
                $view | Export-OfficeProjectReport -Path $outputPath -ReportVariable report
                if ($report.Source -ne 'Project') { throw 'The conversion report is missing' }
                $blocked = $false
                try { $view | Export-OfficeProjectReport -Path $outputPath -NoClobber } catch { $blocked = $true }
                if (-not $blocked) { throw 'NoClobber replaced the report' }
                $view
            } finally { $project | Close-OfficeProject }
            """);
        try {
            var output = shell.Invoke();
            AssertNoErrors(shell);
            var view = Assert.IsType<ProjectView>(Assert.Single(output).BaseObject);
            Assert.Equal("Build", Assert.Single(view.Rows).Name);
            Assert.NotEmpty(view.Render());
            Assert.True(new FileInfo(path).Length > 100);
            if (extension == ".pdf") Assert.Contains("Build", PdfDocument.Load(path).Read().Text);
            else if (extension == ".html") Assert.Contains("Build", File.ReadAllText(path));
            else if (extension == ".xlsx") {
                using var workbook = OfficeIMO.Excel.ExcelDocument.Load(path);
                Assert.True(workbook.Sheets[0].TryGetCellText(2, 2, out string name));
                Assert.Equal("Build", name);
            } else if (extension == ".docx") {
                using var document = OfficeIMO.Word.WordDocument.Load(path);
                Assert.NotEmpty(document.Tables);
            } else {
                using var presentation = OfficeIMO.PowerPoint.PowerPointDocument.Load(path);
                Assert.NotEmpty(presentation.Slides);
            }
        } finally { if (File.Exists(path)) File.Delete(path); }
    }

    [Fact]
    public void LiteralProviderInputsRejectNonFileSystemAndAcceptCustomDrive() {
        string directory = Path.Combine(Path.GetTempPath(), "officeimo-provider-workflow-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(directory);
        try {
            using var runspace = OpenRunspace();
            runspace.SessionStateProxy.SetVariable("rootPath", directory);
            using var shell = PowerShell.Create();
            shell.Runspace = runspace;
            shell.AddScript("""
                New-PSDrive -Name AuditFiles -PSProvider FileSystem -Root $rootPath | Out-Null
                try {
                    $book = New-OfficeEpub -Title Literal
                    $book | Add-OfficeEpubChapter -Title Opening -Text Safe
                    $book | Save-OfficeEpub -Path 'AuditFiles:/book[1].epub'
                    Get-Item -LiteralPath 'AuditFiles:/book[1].epub' | Open-OfficeEpub | Get-OfficeEpubChapter
                    $rejected = $false
                    try { Open-OfficeEpub -Path 'Env:/PATH' -ErrorAction Stop } catch { $rejected = $_.Exception.Message -like '*filesystem*' }
                    if (-not $rejected) { throw 'Non-filesystem provider was accepted' }
                    foreach ($call in @(
                        @{ Command = 'Import-OfficeCsv'; Arguments = @{ As = 'Document' } }
                        @{ Command = 'Import-OfficeCsv'; Arguments = @{ As = 'Object' } }
                        @{ Command = 'Read-OfficeDocument'; Arguments = @{} }
                    )) {
                        $command = $call.Command
                        $arguments = $call.Arguments
                        $rejected = $false
                        try { & $command @arguments -Path 'Env:/*' -ErrorAction Stop } catch { $rejected = $_.Exception.Message -like '*filesystem*' }
                        if (-not $rejected) { throw "$command accepted a non-filesystem discovery provider" }
                    }
                } finally { Remove-PSDrive AuditFiles }
                """);
            var output = shell.Invoke();
            AssertNoErrors(shell);
            Assert.Single(output);
            Assert.True(File.Exists(Path.Combine(directory, "book[1].epub")));
        } finally { Directory.Delete(directory, true); }
    }

    private static Runspace OpenRunspace() {
        var state = InitialSessionState.CreateDefault();
        state.ImportPSModule(new[] { typeof(NewOfficeProjectCommand).Assembly.Location });
        var runspace = RunspaceFactory.CreateRunspace(state);
        runspace.Open();
        return runspace;
    }
    private static void AssertNoErrors(PowerShell shell) => Assert.Empty(shell.Streams.Error);
}
