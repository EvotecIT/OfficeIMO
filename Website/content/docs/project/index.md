---
title: "Project plans in C# and PowerShell"
description: "Build typed Project plans, calculate schedules, and export Gantt charts, dependency networks, and timelines with C# and PowerShell examples."
order: 53
verified: 2026-12-13
---

`OfficeIMO.Project` creates, reads, edits and schedules Microsoft Project files: Project XML, MPP, MPT and MPX. Microsoft Project is not needed.

| Install | For |
|---|---|
| `dotnet add package OfficeIMO.Project` | Plans, schedules, baselines, views and tables |
| `dotnet add package OfficeIMO.Project.Pdf` | PDF reports |
| `dotnet add package OfficeIMO.Workflows` | Word, Excel, PowerPoint, HTML and image reports, and tables in Excel and CSV |
| `Install-Module PSWriteOffice` | All of it from PowerShell |

## Create a plan

<!-- docs-picture: project-create delivery.pdf -->
```csharp
using OfficeIMO.Project;
using OfficeIMO.Project.Pdf;

using var project = ProjectDocument.Create();
project.Name = "Delivery";
project.Settings.StartDate = new DateTime(2026, 10, 5, 8, 0, 0);
project.Calendar = project.Calendars.AddStandardWorkingWeek();

var engineer = project.Resources.AddWork("Engineer");
engineer.StandardRate = 125m;
var design = project.Tasks.Add("Design");
design.Duration = ProjectDuration.WorkingDays(3);
var build = project.Tasks.Add("Build");
build.Duration = ProjectDuration.WorkingDays(5);
project.Dependencies.Add(design, build);
project.Assignments.Add(build, engineer, ProjectUnits.Percent(50));

project.Recalculate(new ProjectScheduleOptions { CalculateAssignments = true });
project.Save("Delivery.mpp");
project.Save("Delivery.xml");
project.CreateView().SaveAsPdf("delivery.pdf");
```

```powershell
$project = New-OfficeProject -Name Delivery -StartDate '2026-10-05 08:00'
$engineer = $project | Add-OfficeProjectResource -Name Engineer -StandardRate 125 -PassThru
$design = $project | Add-OfficeProjectTask -Name Design -DurationDays 3 -PassThru
$build = $project | Add-OfficeProjectTask -Name Build -DurationDays 5 -PassThru
$project | Add-OfficeProjectDependency -Predecessor $design -Successor $build
$project | Add-OfficeProjectAssignment -Task $build -Resource $engineer -UnitsPercent 50

$project | Invoke-OfficeProjectSchedule -CalculateAssignments -Apply | Out-Null
$project | Save-OfficeProject -Path ./Delivery.mpp
$project | Save-OfficeProject -Path ./Delivery.xml
$project | Get-OfficeProjectView -StoredDates | Export-OfficeProjectReport -Path ./delivery.pdf
```

<figure class="imo-docs-result"><a href="/images/docs/project-create.webp" data-pf-media><img src="/images/docs/project-create.webp" alt="A Gantt chart of the Delivery plan: Design takes three days and Build follows it" width="1644" height="474" loading="lazy" decoding="async" /></a><figcaption>The Gantt chart drawn from this plan.</figcaption></figure>

The file extension selects the format: `.mpp`, `.mpt`, `.xml` or `.mpx`. A save fails when the format cannot hold part of the plan. `AssessSave(path)` lists what would be lost; set `LossPolicy = OfficeLossPolicy.Report` in C#, or `-AllowLoss` in PowerShell, to save anyway.

## Read a plan

```csharp
using OfficeIMO.Project;

using var project = ProjectDocument.Load("Delivery.mpp");
foreach (var task in project.AllTasks)
    Console.WriteLine($"{task.Name}: {task.Start:d} to {task.Finish:d}, {task.Duration}, {task.Work?.TotalHours} h");
```

```powershell
$project = Open-OfficeProject ./Delivery.mpp
$project | Get-OfficeProjectTask | Format-Table Uid, Name, Start, Finish, Duration
```

## Change a plan

Loading and saving keep the dates stored in the file. They change only when you recalculate.

```csharp
using OfficeIMO.Project;

using var project = ProjectDocument.Load("Delivery.xml");
var build = project.AllTasks.Single(task => task.Name == "Build");
build.Notes = "Waiting for the new build agent";
project.Dependencies.Single().Lag = ProjectDuration.WorkingDays(1);
project.Recalculate(new ProjectScheduleOptions {
    CalculateAssignments = true,
    TaskDurationOverrides = new Dictionary<int, ProjectDuration> { [build.Uid] = ProjectDuration.WorkingDays(7) }
});
project.Save("Delivery-updated.xml");
```

```powershell
$project = Open-OfficeProject ./Delivery.xml
$build = $project | Get-OfficeProjectTask | Where-Object Name -eq 'Build'
$build.Notes = 'Waiting for the new build agent'
$project.Dependencies[0].Lag = [OfficeIMO.Project.ProjectDuration]::WorkingDays(1)
$project | Invoke-OfficeProjectSchedule -TaskDuration @{ $build.Uid = 7 } -Apply | Out-Null
$project | Save-OfficeProject -Path ./Delivery-updated.xml
```

`TaskDurationOverrides` (`-TaskDuration` in PowerShell) gives an already scheduled task a new length. Its remaining work and cost follow, and recorded progress stays.

## Try a change first

`PreviewScenario` edits a copy and shows what would move. The project stays as it was.

```csharp
using OfficeIMO.Project;

using var project = ProjectDocument.Load("Delivery.xml");
var impact = project.PreviewScenario(copy => copy.Dependencies[0].Lag = ProjectDuration.WorkingDays(5));
foreach (var change in impact.Changes)
    Console.WriteLine($"Task {change.TaskUid}: finish {change.Before?.Finish:d} to {change.After?.Finish:d}");
```

```powershell
$impact = $project | Test-OfficeProjectScenario {
    param($copy)
    $copy.Dependencies[0].Lag = [OfficeIMO.Project.ProjectDuration]::WorkingDays(5)
}
$impact.Changes | Format-Table TaskUid, FinishChange, CostChange
```

## Store a baseline and compare files

```csharp
using OfficeIMO.Project;

using var project = ProjectDocument.Load("Delivery.xml");
var schedule = project.Recalculate(new ProjectScheduleOptions { CalculateAssignments = true });
project.CaptureBaseline(schedule);
project.Save("Delivery-baseline.xml");

using var monday = ProjectDocument.Load("Delivery.xml");
using var friday = ProjectDocument.Load("Delivery-updated.xml");
foreach (var change in monday.Compare(friday).Where(change => change.Target == ProjectChangeTarget.Task))
    Console.WriteLine($"{change.Target} {change.EntityUid} {change.PropertyName}: {change.Before} to {change.After}");
```

```powershell
$project | Invoke-OfficeProjectSchedule -CalculateAssignments -Apply | Out-Null
$project | Set-OfficeProjectBaseline
$project | Save-OfficeProject -Path ./Delivery-baseline.xml

$monday = Open-OfficeProject ./Delivery.xml -ReadOnly
$friday = Open-OfficeProject ./Delivery-updated.xml -ReadOnly
Compare-OfficeProject $monday $friday | Where-Object Target -eq 'Task' | Format-Table Target, EntityUid, PropertyName, Before, After
```

## Level resources

Leveling delays tasks until nobody is booked beyond their available units.

```csharp
using OfficeIMO.Project;

using var project = ProjectDocument.Load("Delivery.xml");
var leveling = project.CalculateLeveling();
foreach (var move in leveling.Moves)
    Console.WriteLine($"Task {move.TaskUid}: {move.OriginalStart:g} to {move.NotBefore:g}");
project.ApplyLeveling(leveling);
```

```powershell
($project | Invoke-OfficeProjectLeveling).Moves
$project | Invoke-OfficeProjectLeveling -Apply | Out-Null
```

## Save a report

```csharp
using OfficeIMO;
using OfficeIMO.Project;
using OfficeIMO.Project.Pdf;
using OfficeIMO.Workflows;

using var project = ProjectDocument.Load("Delivery.mpp");
var view = project.CreateView(new ProjectViewOptions {
    Kind = ProjectViewKind.Gantt,
    Timescale = ProjectViewTimescale.Week,
    PageWidth = OfficeLength.Centimeters(42),
    PageHeight = OfficeLength.Centimeters(29.7)
});
view.SaveAsPdf("Delivery.pdf");
view.SaveAsExcel("Delivery.xlsx");
view.SaveAsImages("charts");
```

```powershell
$options = New-OfficeProjectViewOptions -Kind Gantt -Timescale Week -PageWidth 42cm -PageHeight 29.7cm
$view = $project | Get-OfficeProjectView -Options $options -StoredDates
$view | Export-OfficeProjectReport -Path ./Delivery.pdf
$view | Export-OfficeProjectReport -Path ./Delivery.xlsx
```

`SaveAsWord`, `SaveAsPowerPoint` and `SaveAsHtml` work the same way. `CreateView(options)` shows the stored dates. Pass a calculated schedule as the second argument for calculated dates and for usage views and histograms. In PowerShell, leave out `-StoredDates` to calculate them. Larger plans continue on more pages.

## Move tables to and from Excel or CSV

```csharp
using OfficeIMO.Project;
using OfficeIMO.Workflows;

using var project = ProjectDocument.Load("Delivery.xml");
var export = project.ExportTables();
export.SaveAsExcel("Delivery-tables.xlsx");
foreach (var finding in export.Report.Diagnostics)
    Console.WriteLine(finding.Message);
```

```powershell
$project | Get-OfficeProjectTable -Kind Tasks | Export-Csv ./tasks.csv

$tasks = Import-Csv ./tracker.csv |
    ConvertTo-OfficeProjectTable -Kind Tasks -ColumnMap @{ Uid = 'ID'; Name = 'Task' }
$imported = $tasks | Import-OfficeProjectTable -Name Tracker -StartDate '2026-10-05 08:00'
```

Tables hold the basic columns of tasks, resources, assignments and calendars. The report, or a PowerShell warning, names what they leave out, such as dependencies and baselines.

## Complete report examples

| Example | What it demonstrates | Downloads |
|---|---|---|
| [Delivery Gantt with progress](/showcase/project-delivery-gantt/) | Working durations, dependencies, actual progress, status date, and a launch milestone | Project XML, PNG, SVG, PDF, Word |
| [Parallel dependency network](/showcase/project-dependency-network/) | Parallel work, dependency joins, critical status, and task references | Project XML, PNG, SVG, PDF |
| [Team workload before and after leveling](/showcase/project-team-workload/) | Daily hours per person, double bookings, and leveling | Project XML, PNG, PDF |
| [Release milestone timeline](/showcase/project-milestone-timeline/) | Phase bars, zero-duration milestones, and report snapshots | Project XML, PNG, SVG, PDF, PowerPoint, Excel |

Each walkthrough has the complete code in C# and PowerShell, the rendered output and the files to download.

## Limits

Reports are drawn by OfficeIMO. They do not copy the views and styles saved in a Project file. Native MPP files support a defined set of schedules, fields and edits; the [format and operation matrix](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Project/SUPPORT.md) lists them, and the [Project guide](https://github.com/EvotecIT/OfficeIMO/blob/master/Docs/officeimo.project-guide.md) covers streams, loss reports, custom fields, calendars and MPX.
