# OfficeIMO.Project guide

This guide covers the `OfficeIMO.Project` API beyond the [package README](../Sources/OfficeIMO.Project/README.md), which shows installation and a quick start.

## Stored and calculated values

Load and save retain stored schedule values. Call `CalculateSchedule` to inspect calculated dates and float, and `ApplySchedule` or `Recalculate` to update task dates explicitly. Work, cost, actuals, and timephased values remain independently stored. Microsoft Project may calculate those values when it opens an authored file.

## Chained edits


```csharp
using OfficeIMO.Project;

using var project = ProjectDocument.Create();
project.Name = "Delivery";
project.Settings.StartDate = new DateTime(2026, 10, 5, 8, 0, 0);
project.Calendar = project.Calendars.AddStandardWorkingWeek();

var engineer = project.Resources.AddWork("Engineer").StandardRate(125);
var phase = project.Tasks.AddSummary("Delivery");
var design = phase.Children.Add("Design").Duration(ProjectDuration.WorkingDays(3));
var build = phase.Children.Add("Build").Duration(ProjectDuration.WorkingDays(5));
project.Dependencies.Add(design, build);
project.Assignments.Add(build, engineer, ProjectUnits.Percent(50));
project.Recalculate(new ProjectScheduleOptions { CalculateAssignments = true });
project.Save("delivery.xml");
```

Links and assignments take the task and resource objects. `Dependencies.Add(predecessor, successor, type, lag)` creates a finish-to-start link unless you pass another `ProjectDependencyType`.

Every settable property of tasks, resources, assignments, calendars, settings and the option types has a method that sets it and returns the same object, such as `task.Notes("Signed off")` or `resource.MaxUnits(ProjectUnits.Percent(50))`. The method has the property's name, without an `Is` prefix for flags (`task.Manual()` sets `IsManual`); `calendar.AsBaseCalendar()` sets `IsBaseCalendar`. `Dates(start, finish)` sets both stored dates, `Milestone()` also sets a zero duration, and `Material(label)` makes a resource a material resource with that label.

## Inspect and edit

For external files, start with read-only access and tighter input limits. Each call to `UntrustedDefaults` returns independent options.

```csharp
using var plan = ProjectDocument.Load("delivery.mpp", ProjectLoadOptions.UntrustedDefaults);
var inventory = plan.Inspect();
Console.WriteLine($"{inventory.TaskCount} tasks, {inventory.ResourceCount} resources");
Console.WriteLine(inventory.NativeInfo?.ProducerVersion);
```

`Inspect()` summarizes the loaded model without calculating dates. Counts exclude the reserved project summary, empty rows and unassigned placeholders. Use `AssessSave` to check a particular output format.

Load with read/write access for edits.


```csharp
using var project = ProjectDocument.Load("delivery.xml");
foreach (var task in project.AllTasks)
    Console.WriteLine($"{task.Uid}: {task.Name}, {task.Duration}");

var build = project.AllTasks.Single(task => task.Name == "Build");
build.Notes = "Ready for review";
var report = project.AssessSave();
report.ThrowIfErrors();
report.ThrowIfLoss();
project.Save("delivery-edited.xml");
```

UIDs remain stable across edits and task moves; display IDs follow document order when a structural edit is saved. `Tasks` contains root tasks, `Children` contains immediate children, and `AllTasks` walks the whole hierarchy. Imported projects can include Microsoft's reserved UID 0 summary as a separate root metadata row. That row cannot be moved or used as an outline parent; ordinary root tasks remain parentless.

Use `MoveTo`, collection removal with an explicit `ProjectRemovalMode`, and `Clone` to maintain relationship integrity. `Clone(loadOptions: ...)` accepts explicit input limits for unusually large or deep projects. Objects from another document or removed objects cannot be attached through public setters. `BeginUpdate()` batches revision changes; finish the scope before saving. The document is mutable and is not intended for concurrent mutation.

In MPP12 and MPP14, tasks, resources and assignments share the same note API. Set `Notes` to text, separate paragraphs with `\n`, or assign `null` to clear a readable note. Use `ReadRichNotes()` to obtain a detached RTF document, edit its text runs and call `RichNotes(notes)` to copy the replacement back. Dispose the detached document when done. A plain-text change within one formatted run can retain its style. Check `AssessSave` for ambiguous edits, linked content and formatting loss on text export.

## Streams and lifecycle


```csharp
using var input = File.OpenRead("delivery.xml");
using var project = ProjectDocument.Load(input);
project.Properties.Title = "Review copy";
using var output = new MemoryStream();
project.Save(output);
byte[] xml = output.ToArray();
```

Caller streams remain open. Seekable input is read from its beginning and its position is restored; non-seekable input is buffered within `MaxInputBytes`. Stream output replaces the contents of seekable writable streams. A failed stream write may leave partial output. File saves use the shared atomic file writer and configurable existing-file policy. Explicit save is the default; inherited `OfficeLoadOptions` control access and persistence policy. Disposal does not implicitly save unless automatic persistence was selected.

`LoadAsync` and `SaveAsync` support asynchronous stream/file I/O. Parsing and serialization are CPU work with cancellation checkpoints. `Parse` accepts an XML string and `ToXml` returns one. Use byte or stream operations when unchanged source-byte preservation matters.

## Preservation and loss


An unchanged byte-loaded document saves byte-for-byte by default. For edited documents, the codec updates modeled values in retained source XML, including unknown safe elements and attributes. `ReadDiagnostics` identifies preserved unmodeled content by location. Preservation does not mean that OfficeIMO understands or validates that content.

Structural edits can invalidate references inside unmodeled structures. `AssessSave()` reports this risk and the default loss policy blocks the save. A caller that has reviewed the findings can explicitly choose `new ProjectSaveOptions { LossPolicy = OfficeLossPolicy.Report }` with `OfficeLossPolicy` from the `OfficeIMO` namespace. Validation errors still block output. Fractional dependency lag also requires explicit loss permission because MSPDI writes integer tenths of a minute or integer percent.

Schedule-affecting mutations set `IsScheduleStale`; validation reports the stale stored task dates. Applying a date-only schedule leaves `AreWorkCostTotalsStale` set. Applying a complete assignment calculation updates the work/cost totals and clears that flag when every relevant task and assignment is covered. These flags describe edits in the current document; they do not certify the consistency of imported caches. Dates use `DateTimeKind.Unspecified` and represent local project wall time; no host timezone conversion occurs. Working durations use the project's minutes-per-day/week and days-per-month settings. Elapsed durations count continuous time. Costs are public currency amounts; the XML codec handles MSPDI monetary scaling. New documents use USD deterministically; set `Settings.CurrencyCode` to the intended currency. Loaded documents retain their declared currency or its absence.

## Calculate dates and inspect assignment totals


```csharp
var schedule = project.CalculateSchedule();
schedule.Report.ThrowIfErrors();
foreach (var task in schedule.Tasks)
    Console.WriteLine($"{task.TaskUid}: {task.Start}–{task.Finish}, float {task.TotalSlackMinutes} min");

project.ApplySchedule(schedule);
var analysis = project.AnalyzeAssignments();
foreach (var resource in analysis.Resources)
    Console.WriteLine($"{resource.ResourceUid}: assignment costs {resource.Cost}, stored resource cost {resource.StoredResourceCost}");
```

Calculation is non-mutating and its result belongs to one document revision. Applying an error-free result rejects another document, stale revisions, and unfinished update scopes. A date-only result updates task dates, unstarted automatic-task remaining durations, and missing assignment endpoints while leaving work/cost amounts unchanged. `Recalculate()` combines calculation and application. The scheduling profile covers calendar inheritance, dated work weeks and exceptions, split/overnight shifts, all four dependency kinds, working/elapsed/percentage lag, forward/backward scheduling, constraints, deadlines, summary dates, and float. Use `CalculateAssignments` for the supported work/cost, progress, delay/contour, and differing-calendar profiles. A date-only result with conflicting stored assignment dates cannot be applied. Review [the scheduling boundary](../Sources/OfficeIMO.Project/SUPPORT.md#scheduling-and-assignment-analysis) before relying on an imported project's calculation.

Use `project.Settings.CriticalSlackLimitDays` to classify tasks by their slack. With eight-hour working days, a one-day threshold includes a task with 480 minutes of slack. An explicit `ProjectScheduleOptions.CriticalSlackMinutes` overrides the document value for that calculation, including when set to zero. MPP14 supports thresholds of zero, one and two days.

Use `project.Settings.MultipleCriticalPaths = true` to calculate slack separately for independent paths. For example, when two unlinked tasks start together and have no deadlines, both can be critical even if one finishes earlier. In a finish-based schedule, an explicit `AsSoonAsPossible` constraint selects the early dates. Leave the preference unset to schedule from the finish.

Calendar methods `AddWorkingMinutes`, `WorkingMinutesBetween`, and `GetWorkingIntervals` also work independently of the scheduler. Calendar searches have explicit day limits and cancellation support. `AnalyzeAssignments` reports stored assignment aggregates, actual/remaining inconsistencies, cached resource-total differences, and estimates where uniform rates apply. It never overwrites stored costs or actuals, applies dated rate tables, or levels resources.

When a Project XML file defines `CriticalSlackLimit`, calculation marks a task critical if its total float is at or below that threshold. The threshold is in working days and uses the project's minutes per day. Set `ProjectScheduleOptions.CriticalSlackMinutes` to override it for one calculation. An explicit zero marks tasks with zero or negative total float as critical.

## Create and edit native files


```csharp
using var native = ProjectDocument.Load("delivery.mpp");
Console.WriteLine(native.NativeInfo?.ProducerVersion);
foreach (var task in native.AllTasks)
    Console.WriteLine($"{task.Uid}: {task.Name}, stored start {task.Start}");
native.Save("delivery-copy.mpp");
```

The native codecs use separate generation profiles for Project 98 (MPP8), Project 2000–2003 (MPP9), Project 2007 (MPP12), and modern MPP14. Unchanged saves retain the entire input file exactly. Mapped field edits update source records and retain other streams. Check `project.Inspect().NativeEditSupport` before making a structural change. For an editable MPP12 or MPP14 file, `Rebuild` allows the writer to reconstruct a supported plan after edits. On disk reopen this requires an exact byte match. A file saved by another producer can retain opaque references, curves and calculated totals. Review `AssessSave` and select an allow-loss policy only when the reported limitations are acceptable. Editing an unsupported native field remains an error even with allow-loss selected.

New native documents use the same model. Set a project start and base calendar, and give each assigned work resource its own derived calendar. Save to `.mpp`, or select `ProjectFileFormat.Mpp14` for a stream:

```csharp
using var project = ProjectDocument.Create();
project.Name = "Delivery";
project.Settings.StartDate = new DateTime(2026, 10, 5, 8, 0, 0);
project.Calendar = project.Calendars.AddStandardWorkingWeek();
var engineer = project.Resources.AddWork("Engineer");
engineer.DisplayId = 1;
engineer.IsNull = false;
engineer.Calendar = project.Calendars.Add("Engineer", project.Calendar);
var task = project.Tasks.Add("Design");
task.DisplayId = 1;
task.IsManual = false;
task.IsActive = true;
task.IsNull = false;
task.IsMilestone = false;
task.IsCritical = false;
task.EffortDriven = false;
task.Duration = ProjectDuration.WorkingDays(1);
task.Start = project.Settings.StartDate;
task.Finish = new DateTime(2026, 10, 5, 17, 0, 0);
var assignment = project.Assignments.Add(task, engineer, ProjectUnits.Percent(100));
assignment.Work = ProjectWork.Hours(8);
assignment.Start = task.Start;
assignment.Finish = task.Finish;
project.Save("delivery.mpp");
```

Native authoring covers the scalar and structural profile in [the support matrix](../Sources/OfficeIMO.Project/SUPPORT.md#native-format-feasibility). Unsupported values in a new document are reported before output; explicit loss permission can omit them. The calculated `TotalSlackMinutes` cache has no qualified native field, so saving a newly recalculated model requires accepting that omission. Dates must fit the native six-second precision, and numeric values must fit their native representation. Saving never recalculates work or cost totals.

Use `Save("delivery.mpt")` to write a document template and `ProjectDocument.CreateFromTemplate("delivery.mpt")` to create an editable, unassociated document. The template's objects, identities, and stored schedule remain intact. An explicit destination is required for the new project. `Global.mpt` is an application-wide store and is rejected by path-based operations.

File extensions select XML, MPX, project, or template output. A loaded native document retains its generation when saved to `.mpp` or `.mpt`; a new document uses generation 14. Set `ProjectSaveOptions.Format` to choose another generation or a stream format. Project formats require `.mpp`, template formats require `.mpt`, and the text formats require their matching extensions.

```csharp
var downgrade = new ProjectSaveOptions {
    Format = ProjectFileFormat.Mpp9,
    LossPolicy = OfficeLossPolicy.Report
};
var assessment = project.AssessSave("delivery-2003.mpp", downgrade);
assessment.ThrowIfErrors();
foreach (var diagnostic in assessment.Diagnostics)
    Console.WriteLine(diagnostic.Message);
project.Save("delivery-2003.mpp", downgrade);
```

Changing generations creates target records from the model and reports omitted source content. Older generations cannot represent every modern field, calendar structure, or resource type. XML-to-native conversion uses the same new-document writer. Native-to-XML conversion, including `ToXml`, reports omitted presentation records, curves/rates, custom metadata, and detected notes, calendar metadata, macros, embedded content, or signatures. It requires explicit loss permission. Review the report for the intended format with `AssessSave(new ProjectSaveOptions { Format = ProjectFileFormat.Xml })` before converting.

MPP14 supports selected flat, interrupted and named work contours, actual work, baseline intervals and dated rates. The milestone lag update has its own narrower requirements. MPP12 supports a flat work profile. Selected Project 2000 assignments expose actual and remaining work intervals. Check the [operation matrix](../Sources/OfficeIMO.Project/SUPPORT.md) before relying on a particular field, formula or lookup table. Read-password and write-reservation fixtures are rejected explicitly.

For a new MPP14 file, set `Formula` on a local Text, Number or Flag definition and set `SummaryCalculation` to `ProjectSummaryCalculation.Formula` to evaluate the expression for summary tasks too. Calculate dates and costs first if the expression uses them. Call `project.ApplyCustomFields(project.CalculateCustomFields())` after the last edit and before saving. Applying formula values keeps existing schedule warnings until you recalculate the schedule. Project may rewrite named references such as `[Name]` as numeric references on its next save.

Use `ProjectNativeInfo.Read(stream)` for a bounded inventory without decoding the schedule. It can identify storage classes, selected presentation records and VBA directory metadata. It does not execute content or verify signatures.

For imported MPP14 projects that must meet the qualified date-only profile, calculate with `new ProjectScheduleOptions { RejectUnsupportedNativeTiming = true }` and check `schedule.Report` before applying the proposal. The report identifies native timing records outside the supported profile. For assignment work or costs, export MSPDI XML from the producer and check its calculation report. See the [native scheduling boundaries](../Sources/OfficeIMO.Project/SUPPORT.md#scheduling-and-assignment-analysis).

### Change a lag in an MPP14 file

Set the new lag, recalculate and save. On a supported plan the saved file keeps the stored split work, costs and baselines that a date-only calculation cannot rebuild. Use a new destination to keep the original file.

```csharp
using var plan = ProjectDocument.Load("weekly-plan.mpp");
var link = plan.Dependencies.Single();
var before = link.Successor.Finish;
link.Lag = ProjectDuration.WorkingDays(1);
plan.Recalculate();
Console.WriteLine($"Milestone moved from {before:g} to {link.Successor.Finish:g}");
plan.Save("weekly-plan-updated.mpp");
```

To see the effect first, try the same edit on a copy:

```csharp
var impact = plan.PreviewScenario(copy => copy.Dependencies.Single().Lag = ProjectDuration.WorkingDays(2),
    new ProjectScheduleOptions());
foreach (var change in impact.Changes)
    Console.WriteLine($"{change.TaskUid}: {change.Before?.Finish:g} to {change.After?.Finish:g}");
```

The same edit in PowerShell:

```powershell
$plan = Open-OfficeProject -Path ./weekly-plan.mpp
try {
    $plan.Dependencies[0].Lag = [OfficeIMO.Project.ProjectDuration]::WorkingDays(1)
    $plan | Invoke-OfficeProjectSchedule -Apply | Out-Null
    $plan | Save-OfficeProject -Path ./weekly-plan-updated.mpp
} finally {
    $plan | Close-OfficeProject
}
```

Other plans either fail to recalculate with a reason, or report the loss and block the save. See [MPP14 lag edits](../Sources/OfficeIMO.Project/SUPPORT.md#mpp14-milestone-lag-updates) for the plan shape, calendar and lag requirements.

## Read and write MPX


```csharp
using var exchange = ProjectDocument.Load("delivery.mpx");
exchange.AllTasks.First(task => task.Uid > 0).Notes = "First line\nSecond line";
var options = new ProjectSaveOptions {
    Format = ProjectFileFormat.Mpx4,
    MpxEncoding = ProjectMpxEncoding.Windows1252,
    MpxSeparator = ';',
    LossPolicy = OfficeLossPolicy.Report
};
exchange.AssessSave("delivery-edited.mpx", options).ThrowIfErrors();
exchange.Save("delivery-edited.mpx", options);
```

MPX 4.0/4.1 input supports English field values, [selected localized tables and values](../Sources/OfficeIMO.Project.Tests/Fixtures/MpxLocalized/README.md), numeric field tables, declared numeric/date conventions, quoted fields, multiline notes, and ANSI Windows-1252, DOS 437/850, or Macintosh Roman. New output uses MPX 4.0 and writes explicit date/time values. Unchanged output retains the original bytes; edited output uses a canonical record layout. Unsupported fields and records remain in the original bytes and require explicit loss permission before a rewrite omits them. Encodings never silently replace unsupported characters.

MPX carries currency formatting rather than a currency identity. Set `Settings.CurrencyCode` explicitly before converting an MPX input without that identity to XML. Conversion does not infer a currency from `$` or another display symbol. Calendar labels, additional baseline slots, unsupported custom fields, and features outside the MPX profile appear in the pre-write report. See [the MPX matrix](../Sources/OfficeIMO.Project/SUPPORT.md#mpx-exchange) for limits.

## Calculate work, cost, and resource capacity


Assignment calculation is explicit. It uses task and resource calendars, availability, rates, progress, and supported timephased inputs to produce a revision-bound result. Inspect diagnostics before applying it:

```csharp
project.Settings.StatusDate = new DateTime(2026, 10, 7, 8, 0, 0);
var calculated = project.CalculateSchedule(new ProjectScheduleOptions {
    CalculateAssignments = true,
    RescheduleRemainingAfterStatusDate = true
});
calculated.Report.ThrowIfErrors();
var capacity = project.AnalyzeResourceAllocation(calculated);
project.ApplySchedule(calculated);
```

Set `Settings.StatusDate` when rescheduling remaining work. `RedistributeEffortDrivenWork` and `RecalculateActualCosts` opt into their respective calculations; ordinary load/save keeps stored values. Use `CaptureBaseline` to capture a calculated baseline and `AnalyzeEarnedValue` to inspect planned value, earned value, actual cost, and variance against a selected baseline.

`CalculateLeveling` is a separate, non-mutating operation. Its options bound iterations and delay, choose priority ordering, restrict moves to available slack, and optionally split eligible work. `ApplyLeveling` applies a valid current result. See [the scheduling matrix](../Sources/OfficeIMO.Project/SUPPORT.md#scheduling-and-assignment-analysis) for unsupported combinations and tie-breaking rules.

Custom-field formulas use `CalculateCustomFields` followed by `ApplyCustomFields`. `SetCustomFieldValue` takes text or an entry of the field's `LookupTable`, and `GetCustomFieldValue` returns the text. Outline codes use the same methods: their tables nest entries and describe each level with a mask, and the text includes every level, such as `Design.02`. Tables that several fields can share are in `project.LookupTables`. `EvaluateIndicators` applies explicit typed rules. `AddRecurringTask` creates finite occurrences from caller-provided starts; recurrence rules can generate those starts within a bounded range.

External scheduling requires an explicit `ProjectExternalProjectResolver`. OfficeIMO does not discover or fetch linked files. Resource-pool analysis uses caller-supplied document, schedule, and resource bindings; it reports shared capacity without changing other projects.

## Create views and exchange tables


```csharp
var calculated = project.CalculateSchedule(new ProjectScheduleOptions { CalculateAssignments = true });
calculated.Report.ThrowIfErrors();
var view = project.CreateView(new ProjectViewOptions {
    Kind = ProjectViewKind.Gantt,
    Timescale = ProjectViewTimescale.Week,
    BaselineNumber = 0
}, calculated);
foreach (var row in view.Rows)
    Console.WriteLine($"{row.Name}: {row.Start} — {row.Finish}");
```

Views are immutable snapshots. Without a schedule, `CreateView(options)` shows the dates stored in the document and never calculates; usage layouts and resource filters need a schedule. `PageWidth`, `PageHeight` and `Margin` are `OfficeLength` values, such as `OfficeLength.Centimeters(42)`. Available layouts are Gantt, task usage, resource usage, resource histogram, network, timeline, and table. Options select tasks/resources, columns, dates, critical tasks, summaries, parent groups, baseline, and page dimensions. `Render()` creates portable drawing pages. Native Project view definitions and styles are not imported into these layouts.

Gantt, resource usage, and resource histogram default to UID and name columns, leaving more room for the time axis. Other layouts default to UID, name, start, and finish; set `Columns` to choose an explicit set. Labels, column headers, and network nodes wrap before pagination. Milestones use diamond markers, and critical status colors the chart rather than the task text. Portable pages trim unused height by default; set `FitPageHeightToContent = false` to retain the configured `PageHeight`. Content that cannot fit within the page or page budget fails explicitly.

`ExportTables()` returns tasks, resources, assignments and calendar intervals as mapped tables. Tables hold basic columns only, so the result's `Report` lists what was left out, such as dependencies, baselines or custom fields. `maxRows` and `maxCells` limit their size. `ProjectDocument.ImportTables` creates a new document from explicit column mappings and import options. These tables are a data-exchange contract, not a complete project backup.

Gantt views include progress bars and summary caps. Set `ShowProgress = false` to hide progress, or set `StatusDate` to draw a reference line. Network views place dependency stages in columns and parallel tasks in separate lanes. Cards show dates, progress, and incoming/outgoing dependency references with continuation page numbers. Set `NetworkLayout = ProjectNetworkLayout.Compact` for the sequential grid. Dependency pagination can select noncontiguous rows; use each page's `RowIndices` to map its cards to source rows.

[OfficeIMO.Project.Pdf](../Sources/OfficeIMO.Project.Pdf/README.md) adds `view.SaveAsPdf(...)`. [OfficeIMO.Workflows](officeimo.workflows-guide.md#project-reports-and-table-exchange) adds Word, PowerPoint, Excel, HTML and image reports, and moves tables to and from CSV and Excel.

## Coverage and limits


See [the operation matrix](../Sources/OfficeIMO.Project/SUPPORT.md) for tested features, dialects, native-format boundaries, and platform evidence. It identifies the supported native curves and the scope of advanced calculation and reports. Native view/style fidelity and online service integration remain outside these profiles.

Input limits bound bytes, XML characters/depth/elements/attributes, task outlines, entity counts, native variable values, timephased intervals, and retained diagnostics. DTDs and external entities are prohibited. No linked project, schema, image, or other external resource is fetched. Set `ProjectLoadOptions` deliberately for unusually large trusted files; output has a separate `MaxOutputBytes` limit.
