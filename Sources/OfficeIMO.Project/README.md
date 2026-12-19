# OfficeIMO.Project

[![nuget version](https://img.shields.io/nuget/v/OfficeIMO.Project)](https://www.nuget.org/packages/OfficeIMO.Project)
[![nuget downloads](https://img.shields.io/nuget/dt/OfficeIMO.Project?label=nuget%20downloads)](https://www.nuget.org/packages/OfficeIMO.Project)

Create, read, edit and schedule Microsoft Project files in .NET without Microsoft Project or COM. `OfficeIMO.Project` works with Project XML (MSPDI), native MPP and MPT files of generations 8, 9, 12 and 14, and MPX 4, through one typed model.

## Install

```sh
dotnet add package OfficeIMO.Project
```

## Quick start

<!-- powerforge:code source="Build/DocumentationExamples/Project/Program.cs" region="QuickStart" -->
```csharp
using OfficeIMO.Project;

using var project = ProjectDocument.Create();
project.Name = "Delivery";
project.Settings.StartDate = new DateTime(2026, 10, 5, 8, 0, 0);
project.Calendar = project.Calendars.AddStandardWorkingWeek();

var engineer = project.Resources.AddWork("Engineer");
var phase = project.Tasks.AddSummary("Delivery");
var design = phase.Children.Add("Design");
design.Duration = ProjectDuration.WorkingDays(3);
var build = phase.Children.Add("Build");
build.Duration = ProjectDuration.WorkingDays(5);
project.Dependencies.Add(design, build);
project.Assignments.Add(build, engineer, ProjectUnits.Percent(50));
project.Recalculate(new ProjectScheduleOptions { CalculateAssignments = true });
project.Validate().ThrowIfErrors();
project.Save("Delivery.xml");
project.Save("Delivery.mpp");
```
<!-- /powerforge:code -->

For a recurring closure, set the working status and use the same
`ProjectRecurrenceRule` used for task series. This example closes every
third Monday and Wednesday for six occurrences. Run it before scheduling.

```csharp
var closure = project.Calendar!.Exceptions.Add();
closure.Name = "Maintenance";
closure.IsWorking = false;
closure.SetRecurrence(new ProjectRecurrenceRule {
    Start = new DateTime(2026, 10, 5),
    Frequency = ProjectRecurrenceFrequency.Weekly,
    Interval = 3,
    DaysOfWeek = new[] { DayOfWeek.Monday, DayOfWeek.Wednesday },
    Count = 6
});
```

`GetRecurrence()` returns a detached copy. Change it and call
`SetRecurrence(rule)` to apply the new dates to the exception.

For a new plan, assignment calculation fills missing task flags, display IDs and zero dependency lags. Loading and saving keep stored schedule values. Use `CalculateSchedule` to preview dates, `ApplySchedule` to accept a preview or `Recalculate` to calculate and apply in one step.

## Preview a schedule change

Try a two-day lag between design and build in the delivery example. The callback
edits a temporary copy. Each change includes the original and proposed task
results, even when several tasks share a name.

<!-- powerforge:code source="Build/DocumentationExamples/Project/Program.cs" region="Scenario" -->
```csharp
var preview = project.PreviewScenario(copy => {
    copy.Dependencies[0].Lag = ProjectDuration.WorkingDays(2);
});
foreach (var change in preview.Changes) {
    Console.WriteLine($"{change.TaskUid}  {change.FinishChange}  {change.CostChange}");
}
```
<!-- /powerforge:code -->

The default preview calculates assignment work and costs. Pass explicit
`ProjectScheduleOptions` to choose another profile. A missing cost stays unknown.

## Capture a baseline

Set an hourly rate on the delivery plan and capture the schedule returned by
`Recalculate`. The summary starts with design on 5 October. Its 20 hours of
assigned work and 2,500 in cost start with build on 8 October.

<!-- powerforge:code source="Build/DocumentationExamples/Project/Program.cs" region="Baseline" -->
```csharp
engineer.StandardRate = 125m;
var schedule = project.Recalculate(new ProjectScheduleOptions { CalculateAssignments = true });
project.CaptureBaseline(schedule);
project.Save("Delivery-Baseline.mpp");
```
<!-- /powerforge:code -->

Capture uses slot zero by default. Use `baselineNumber` for slots 1–10 and
`overwrite: true` to replace an existing slot. Capturing changes the document,
so calculate a current result before capturing another baseline. See the
[native support matrix](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Project/SUPPORT.md) for supported work and cost intervals.
Check `preview.Before.Report` and `preview.After.Report` for calculation warnings.
A preview leaves the source unchanged. To keep an edit, make it on the source
and recalculate.

## Save a report

`CreateView` captures a Gantt chart or another layout. Add the `OfficeIMO.Project.Pdf` package to save it as a PDF.

```csharp
using OfficeIMO.Project;
using OfficeIMO.Project.Pdf;

using var project = ProjectDocument.Load("Delivery.mpp");
project.CreateView().SaveAsPdf("Delivery.pdf");
```

Word, Excel, PowerPoint, HTML and image reports work the same way through `OfficeIMO.Workflows`: `SaveAsWord`, `SaveAsExcel`, `SaveAsPowerPoint`, `SaveAsHtml` and `SaveAsImages`.

## Add a lookup choice

For a project with an existing flat text lookup on Text2, append a choice
and assign it to task UID 1. The table assigns the new ID and GUID.

```csharp
using var project = ProjectDocument.Load("Plan.mpp");
var field = project.CustomFields.Single(f => f.FieldName == "Text2");
var table = field.LookupTable
    ?? throw new InvalidOperationException("Text2 needs a lookup table.");
var choice = table.AddTextValue("Review", "Pending approval");
project.SetCustomFieldValue(project.Tasks.GetByUid(1), field, choice);
project.ApplyCustomFields(project.CalculateCustomFields());
project.Save("Review.mpp");
```

When defining a new field, use `var field = project.AddTaskTextLookup(2, "State");`
and add choices with `field.LookupTable!.AddTextValue("Review")`.
New MPP14 files support separate restricted lists on Text1 through Text30.
See the [native support matrix](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Project/SUPPORT.md) for the MPP14 append limits.

## What it does

- **Author projects** with tasks, summaries, durations, dependencies, calendars, resources and assignments, with properties or chained calls.
- **Inspect a native file** with `ProjectNativeInfo.Read(stream)` for generation, template status and storage inventory. Use `project.Inspect()` on a loaded document for task and assignment counts.
- **Read and edit** existing Project XML, MPP and MPX files, and keep what the model doesn't change.
- **Inspect inserted projects** with `task.Subproject?.Name` and `task.Subproject?.IsReadOnly`. The stored name can contain an untrusted path. Loading the parent never opens a linked schedule.
- **Edit task, resource and assignment notes** with `task.Notes` for text or `task.ReadRichNotes()` and `task.RichNotes(notes)` for formatted MPP12 and MPP14 paragraphs. Dispose the detached RTF document after use.
- **Create native files** without a seed file, for the qualified MPP generations.
- **Calculate** task dates, float, work, cost and resource capacity, and inspect assignment totals.
- **Change a lag in a Project-authored MPP14 file** on a supported plan, recalculate, and save a new MPP with the split work and baseline intact.
- **Views and tables** for exchange, and conversion reports for anything a target can't carry.
- **Bounded input**: limits on bytes, XML size and depth, outlines and timephased data; DTDs and external entities are refused.

The [Project guide](https://github.com/EvotecIT/OfficeIMO/blob/master/Docs/officeimo.project-guide.md) shows each of these with examples.

## Limits

MPP14 supports selected flat, interrupted and named contours. MPP12 supports unstarted flat work at 50% or 100% allocation. For a strict dependency change on a Project-authored file, check the [MPP14 milestone update profile](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Project/SUPPORT.md#mpp14-milestone-lag-updates). View and style fidelity and online services are outside the current profiles. Microsoft Project may recalculate work and cost when it opens an authored file. The [operation matrix](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Project/SUPPORT.md) lists tested features, dialects and native-format boundaries.

## Learn more

- [OfficeIMO.Project on officeimo.com](https://officeimo.com/products/project/) and the [Project docs](https://officeimo.com/docs/project/).
- [Project guide](https://github.com/EvotecIT/OfficeIMO/blob/master/Docs/officeimo.project-guide.md) and the [operation matrix](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Project/SUPPORT.md).
- PowerShell: [PSWriteOffice](https://github.com/EvotecIT/OfficeIMO/blob/master/PowerShell/PSWriteOffice/README.MD) (`Open-OfficeProject`, `Invoke-OfficeProjectSchedule`, `Export-OfficeProjectReport`).

## Save policy

Project blocks lossy saves by default. Call `project.AssessSave(path, options)` to check the destination format and inspect `Diagnostics` before writing. If the reported losses are acceptable, set `options.LossPolicy` to `OfficeLossPolicy.Report` from the `OfficeIMO` namespace and pass those options to `project.Save(path, options)`. Errors still block output.

`ProjectSaveOptions` defaults to a 128 MiB output limit and replaces an existing destination file. Set `MaxOutputBytes` and `FileConflict` to change those defaults. Leave `Culture` and `Progress` unset.

## Targets and dependencies

- Targets: `netstandard2.0` and `net10.0`, plus `net472` on Windows.
- Dependencies: `OfficeIMO.Core` and `OfficeIMO.Rtf` (native task notes).
- License: MIT.

<!-- officeimo-operation-catalog:start -->
## Generated capability summary

This table is generated from the package-neutral OfficeIMO operation catalog. The detailed source contracts remain authoritative for feature-level behavior and limitations.

| Operation | Supported | Partial | Preserved | Rejected | Unsupported | Not applicable |
| --- | ---: | ---: | ---: | ---: | ---: | ---: |
| Create | 3 | 0 | 0 | 0 | 0 | 0 |
| Read | 3 | 0 | 0 | 0 | 0 | 0 |
| Edit | 3 | 0 | 0 | 0 | 0 | 0 |
| Preserve | 3 | 0 | 0 | 0 | 0 | 0 |
| Inspect | 3 | 0 | 0 | 0 | 0 | 0 |
| Validate | 3 | 0 | 0 | 0 | 0 | 0 |
| Convert | 0 | 6 | 0 | 0 | 0 | 0 |

The complete rows for `OfficeIMO.Project` are published in the [generated operation contract](https://github.com/EvotecIT/OfficeIMO/blob/master/Docs/Compatibility/generated/package-operations.md).
<!-- officeimo-operation-catalog:end -->
