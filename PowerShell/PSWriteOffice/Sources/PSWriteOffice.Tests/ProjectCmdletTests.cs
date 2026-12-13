using System.Management.Automation;
using System.Management.Automation.Runspaces;
using OfficeIMO.Project;
using PSWriteOffice.Cmdlets.Project;

namespace PSWriteOffice.Tests;

[Collection(PowerShellRunspaceCollection.Name)]
public sealed class ProjectCmdletTests {
    [Theory]
    [InlineData(".xml")]
    [InlineData(".mpp")]
    public void ProjectPipelineSchedulesSavesAndReadsTasksAndAssignments(string extension) {
        string directory = Path.Combine(Path.GetTempPath(), "officeimo-project-cmdlets-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(directory);
        try {
            var state = InitialSessionState.CreateDefault();
            state.ImportPSModule(new[] { typeof(NewOfficeProjectCommand).Assembly.Location });
            using var runspace = RunspaceFactory.CreateRunspace(state);
            runspace.Open();
            runspace.SessionStateProxy.SetVariable("outputPath", Path.Combine(directory, "delivery" + extension));
            using var shell = PowerShell.Create();
            shell.Runspace = runspace;
            shell.AddScript("""
                $project = New-OfficeProject -Name Delivery -StartDate '2026-10-20 08:00'
                try {
                    $design = $project | Add-OfficeProjectTask -Name Design -DurationDays 3 -PassThru
                    $design.DisplayId = 42
                    $build = $project | Add-OfficeProjectTask -Name Build -DurationDays 5 -PassThru
                    $engineer = $project | Add-OfficeProjectResource -Name Engineer -StandardRate 125 -PassThru
                    if ($design.DisplayId -ne 42) { throw "Adding a task or resource replaced an explicit display ID" }
                    $project.NormalizeDisplayIds()
                    $project | Add-OfficeProjectDependency -Predecessor $design.Uid -Successor $build.Uid
                    $project | Add-OfficeProjectAssignment -Task $build.Uid -Resource $engineer.Uid -UnitsPercent 50
                    $project | Invoke-OfficeProjectSchedule -CalculateAssignments -Apply -WhatIf
                    if ($null -ne $build.Start) { throw "WhatIf applied the schedule" }
                    $schedule = $project | Invoke-OfficeProjectSchedule -CalculateAssignments -Apply
                    if ($schedule.ModelRevision -ne $project.Revision) { throw "Applied schedule is already stale" }
                    $project | Save-OfficeProject -Path $outputPath -WhatIf
                    if (Test-Path -LiteralPath $outputPath) { throw 'WhatIf wrote the project' }
                    if ([IO.Path]::GetExtension($outputPath) -eq '.mpp') {
                        $slack = $build.TotalSlackMinutes
                        $build.TotalSlackMinutes = 30
                        try {
                            $project | Save-OfficeProject -Path $outputPath -ReportVariable blockedReport -ErrorAction Stop
                            throw 'Strict native save unexpectedly accepted inconsistent slack'
                        } catch {
                            if (-not $blockedReport.HasLoss) { throw }
                        }
                        if (Test-Path -LiteralPath $outputPath) { throw 'Rejected save wrote a destination' }
                        $build.TotalSlackMinutes = $slack
                    }
                    $project | Save-OfficeProject -Path $outputPath -ReportVariable saveReport
                    if ($null -eq $saveReport -or $saveReport.HasLoss) { throw "Expected a lossless schedule" }
                    Get-Item -LiteralPath $outputPath | Open-OfficeProject -ReadOnly
                } finally {
                    $project | Close-OfficeProject
                }
                """);
            var output = shell.Invoke();
            Assert.Empty(shell.Streams.Error);
            using var saved = Assert.IsType<ProjectDocument>(Assert.Single(output).BaseObject);
            Assert.Equal(new[] { "Design", "Build" }, saved.AllTasks.Select(task => task.Name));
            Assert.Equal("Engineer", Assert.Single(saved.Resources, resource => resource.Uid != 0).Name);
            Assert.Equal(1200m, Assert.Single(saved.Assignments).Work?.Minutes);
            Assert.Single(saved.Dependencies);
            Assert.All(saved.AllTasks, task => Assert.NotNull(task.Start));
        } finally {
            Directory.Delete(directory, true);
        }
    }

    [Fact]
    public void BaselineScenarioComparisonAndLevelingCommandsWorkOnOnePlan() {
        var state = InitialSessionState.CreateDefault();
        state.ImportPSModule(new[] { typeof(NewOfficeProjectCommand).Assembly.Location });
        using var runspace = RunspaceFactory.CreateRunspace(state);
        runspace.Open();
        using var shell = PowerShell.Create();
        shell.Runspace = runspace;
        shell.AddScript("""
            $project = New-OfficeProject -Name Delivery -StartDate '2026-10-19 08:00'
            try {
                $design = $project | Add-OfficeProjectTask -Name Design -DurationDays 2 -PassThru
                $build = $project | Add-OfficeProjectTask -Name Build -DurationDays 2 -PassThru
                $engineer = $project | Add-OfficeProjectResource -Name Engineer -StandardRate 100 -PassThru
                $project | Add-OfficeProjectAssignment -Task $design.Uid -Resource $engineer.Uid
                $project | Add-OfficeProjectAssignment -Task $build.Uid -Resource $engineer.Uid
                $project | Invoke-OfficeProjectSchedule -CalculateAssignments -Apply | Out-Null
                $project | Set-OfficeProjectBaseline
                $longer = $project | Invoke-OfficeProjectSchedule -TaskDuration @{ $build.Uid = 4 }
                $length = ($longer.Tasks | Where-Object TaskUid -eq $build.Uid).Duration.ToString()
                $original = $project.Clone()

                $impact = $project | Test-OfficeProjectScenario { param($plan) $plan.Tasks.GetByUid($design.Uid).ConstraintType = 'StartNoEarlierThan'; $plan.Tasks.GetByUid($design.Uid).ConstraintDate = '2026-10-21 08:00' }
                if ($null -ne $design.ConstraintDate) { throw 'The scenario changed the project' }

                $plan = $project | Invoke-OfficeProjectLeveling
                if ($build.Start -ne $design.Start) { throw 'Leveling without -Apply moved a task' }
                $project | Invoke-OfficeProjectLeveling -Apply | Out-Null

                [pscustomobject]@{
                    Longer = $length
                    Baselines = $design.Baselines.Count
                    ScenarioTasks = @($impact.Changes | ForEach-Object TaskUid)
                    Moves = $plan.Moves.Count
                    Later = [Math]::Abs(($build.Start - $design.Start).TotalDays) -ge 2
                    Changed = @(Compare-OfficeProject $original $project | Where-Object { $_.Target -eq 'Task' -and $_.PropertyName -eq 'Start' }).Count
                }
                $original.Dispose()
            } finally { $project | Close-OfficeProject }
            """);
        var results = shell.Invoke();
        Assert.Empty(shell.Streams.Error);
        var output = Assert.Single(results);
        Assert.Equal("4 days", output.Properties["Longer"].Value);
        Assert.Equal(1, output.Properties["Baselines"].Value);
        Assert.NotEmpty((object[])output.Properties["ScenarioTasks"].Value);
        Assert.Equal(1, output.Properties["Moves"].Value);
        Assert.Equal(true, output.Properties["Later"].Value);
        Assert.Equal(1, output.Properties["Changed"].Value);
    }
}
