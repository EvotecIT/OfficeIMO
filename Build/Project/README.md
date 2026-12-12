# Project interoperability verification

These opt-in tools produce synthetic fixtures and compare OfficeIMO output with Microsoft Project. They are outside the runtime package; the console verifier is outside the normal solution. Run from the repository root and choose new output directories so evidence is not overwritten.

## Build and run

```powershell
dotnet test Sources/OfficeIMO.Project.Tests -c Release
dotnet build Sources/OfficeIMO.Project.Verification -c Release

# Windows PowerShell 5.1 and an installed, licensed Microsoft Project are required.
powershell.exe -NoProfile -File Build/Project/New-ProjectFixtures.ps1 -OutputPath ./artifacts/project/fixtures

dotnet run --project Sources/OfficeIMO.Project.Verification -c Release -- `
    Sources/OfficeIMO.Project.Tests/Fixtures/Project2024/delivery.xml ./artifacts/project/xml-proof

powershell.exe -NoProfile -File Build/Project/Test-ProjectInteroperability.ps1 `
    -InputPath ./artifacts/project/xml-proof/authored.xml -OutputPath ./artifacts/project/readback
```

The default console operation verifies unchanged bytes, checks imported work/cost against the delivery fixture, edits its name/notes, and authors a separate project. The application oracle records tasks, resource types, assignments, calendar exceptions, producer build, and hashes. Optional `-ExpectedPath` accepts a JSON subset of expected records, selected by UID or name, and fails when selected values differ. Lifecycle cases also check the task count, parent UIDs and all task/resource assignment pairs. The application hides its Project 98 baseline calendar from `BaseCalendars`. The `exportedCalendars` section checks its UID, name and exception count against the application XML export. `-NativeRoundTrip` saves another MPP through Microsoft Project, reopens it, and fails if the observed model changes. `-ApplicationAlerts` enables application dialogs for an attended run.

Other console operations:

| Command | Arguments | Purpose |
| --- | --- | --- |
| `corpus` | fixture directory, new output directory | Validate and edit every XML fixture |
| `edit-cases` | fixture directory, new output directory | Produce calendar date/removal and resource authoring cases with expected readback subsets |
| `schema` | input XML, local XSD | Validate offline; report whether the documented application namespace alias was applied |
| `cancellation` | 100,000-task input XML, new output directory | Request cancellation during load/save, check the five-second response budget and unchanged file destination |
| `native-probe` | paired MPP path, new output directory | Bounded compound/record inspection, stream-preserving rewrite, fixed-width name edit, and minimal new-container experiment |
| `native-corpus` | paired fixture path/directory, new output directory, optional file pattern | Compare native/MPX fields and effective calendars with independent XML, checking scalar task and resource custom fields in both directions; retain defaults, calculated values, cache differences, and unqualified fields as separate observations |
| `raw-work` | input MPP, independent raw work JSON | Compare all actual and remaining regular work intervals by assignment UID, type, start, finish and minutes. Verify source SHA-256, reader version and unchanged-save bytes. |
| `native-author-proof` | output MPP path, optional `Mpp8`, `Mpp9`, `Mpp12`, or `Mpp14` | Author a native project without a seed, with hierarchy, dependency, resource assignment, calendars, baseline, and custom alias/value |
| `native-lifecycle-proof` | source MPP path, new output directory | Exercise field growth, add/delete/reparent, calendar edits, templates, and template instantiation while retaining the source generation |
| `mpx-lifecycle-proof` | `new` or source MPX path, new output directory | Exercise unchanged save, field growth, structural/calendar edits, notes, and clearing values |
| `mpx-encoding-proof` | new output directory | Write representative Windows-1252, DOS 437/850, and Macintosh Roman fixtures |
| `mpx-scale` | task count (1–9000), `load` or `cancel` | Load 30 assignments and up to eight predecessor links per task; verify entity/link/work totals and report timing, allocation, or cancellation |
| `conversion-matrix` | new output directory | Assess, save, and reopen all 100 format pairs; verify core identities and mapped assignment values; record losses |
| `native-schema` | producer MPP path, new output directory | Reproduce generation-specific storage definitions without copying document records, strings, process pointers, or template payloads |
| `native-edit-proof` | producer `delivery.mpp` path, new output directory | Exercise field growth, structural changes, identities, calendar bindings, custom scalars, all baseline slots, templates, and XML conversion through the public API |
| `schedule-corpus` | fixture directory with `manifest.json` and paired XML/MPP input, new output directory | Compare manifest-declared cases for expected producer task UIDs, dates, durations, float, and critical flags. The standard Project 2024 suites retain their required cases and skip fixtures outside the date-only scheduling profile. |
| `schedule-scale` | task count, `dense` or `cancel` | Build a graph with up to four predecessors per task; verify its finish independently or exercise cooperative cancellation |
| `schedule-edit` | `authored` or XML path, new output directory | Author a calculated resource/calendar schedule, or exercise guarded recalculation of an imported input |
| `schedule-readback` | expected JSON, producer re-export XML | Verify applied dates after the independent application opens and exports calculated XML |
| `advanced-schedule` / `advanced-readback` | fixture directory and new output directory / expected XML and application re-export XML | Calculate and apply the supported assignment profile, then compare application dates/work/cost |
| `advanced-authored` | new output directory | Author resource leveling and a captured baseline |
| `custom-fields` / `custom-readback` | input XML and new output directory / expected XML and application re-export XML | Edit and calculate local formulas and verify application values |
| `outline-codes` | producer outline XML, new output directory | Author and edit shared hierarchical lookup values for application readback |
| `split-authored` | new output directory | Produce interrupted, delayed, completed, and recurring task cases |
| `native-layout` / `native-records` | MPP path, new output directory | Inspect inert stream bytes or producer-mapped values for differential format research |
| `scale-create` | output XML, task count, shape | Generate one deterministic scale input |
| `scale-read-edit-save` | input XML, task count, shape | Exercise lifecycle and independently verify output records |

The native probe requires the paired XML beside the MPP for record comparison. Its minimal-container experiment is intentionally incomplete: conventional stream names alone are not a valid MPP document. Use `native-author-proof` and `native-edit-proof` for the public writer, then run their outputs through the application oracle with `-NativeRoundTrip`. The oracle's re-export XML exposes additional values for independent checks of baselines, custom fields, and calendar references. `New-ProjectFixtures.ps1 -ScenarioNames` also supports constraints, backward schedules, work/cost rules, local custom fields/all baseline slots, dated work weeks, and protected-file scenarios.

Use `New-ProjectFixtures.ps1 -NativeFormat MPP12` to create the tested Project 2007 export from a modern installed application. The normal output uses MPP14. `-NativeRoundTrip` saves in the installed application's default native format; use the recorded input/output generation when interpreting a legacy import check.

The optional [independent verifier](../../Sources/OfficeIMO.Project.IndependentVerification/README.md) uses MPXJ only as an external reader/writer oracle. It is outside the normal solution and runtime package. [Historical fixture provenance](historical-fixtures.json) records immutable source URLs, hashes, and the upstream repository license. Those third-party binaries are not redistributed here. Download only fixtures needed for a selected check into a separate verification directory and verify their SHA-256 values.

For the MPP8 task schema run `native-schema` on `Xtask-flags-project98-mpp8.mpp` and compare the emitted `ProjectNativeSchema8Catalog.Task.cs`. The 316-byte Project 98 and 366-byte Project 2003 task layouts have the same 263 field descriptors and different record state, presence and index offsets. Check each authored task flag separately in MPP8 and MPT8 with one true flag per row. Compare the source field IDs and values in both directions because the independent XML export can omit a flag entirely. Use `mpp8flags1.mpp` and `mpp8flags2.mpp` for retired records. The first retains live assignment UIDs 1, 3, 8, 10, 12, 14, 16 and 17. Its task UIDs 5 to 8 and the second file's assignment UID 37 are retired.

Independent-reader acceptance, mapped-field comparison, and Microsoft Project readback are separate checks. The matrix's core identity checks alone do not establish calendar, custom-field, or application fidelity. Run the independent export and `native-corpus` comparison, then the application oracle on formats that the installed application supports. Calendar comparisons include ordinary weeks and dated exceptions; observations distinguish stored values from independently derived defaults, WBS, remaining duration, and critical flags.

## Weekly MPP14 dependency update

The [weekly update fixture manifest](../../Sources/OfficeIMO.Project.Tests/Fixtures/Project2024WeeklyUpdate/manifest.json) identifies the Microsoft Project producer, the flat and split input pairs, and the independent Project outputs after raising the existing finish-to-start lag from zero to one working day. The managed verifier checks the original file's byte identity on unchanged save, previews the lag edit against both producer XML exports, saves under the default strict policy, and checks the immediately reopened MPP14.

```powershell
$fixtures = 'Sources/OfficeIMO.Project.Tests/Fixtures/Project2024WeeklyUpdate'
$verifier = 'Sources/OfficeIMO.Project.Verification/bin/Release/net10.0/OfficeIMO.Project.Verification.dll'
$scratchRoot = if ($env:EVOTEC_SCRATCH_ROOT) { $env:EVOTEC_SCRATCH_ROOT } else { [IO.Path]::GetTempPath() }
$scratch = Join-Path $scratchRoot ('officeimo-project-weekly-' + [Guid]::NewGuid().ToString('N'))
foreach ($shape in 'flat', 'split') {
    $beforeMpp = Join-Path $fixtures "$shape-before.mpp"
    $afterMpp = Join-Path $fixtures "$shape-after.mpp"
    $beforeXml = Join-Path $fixtures "$shape-before.xml"
    $afterXml = Join-Path $fixtures "$shape-after.xml"
    $proof = Join-Path $scratch "$shape-managed"
    $application = Join-Path $scratch "$shape-application"

    dotnet $verifier weekly-update-proof $beforeMpp $beforeXml $afterXml $proof
    if ($LASTEXITCODE -ne 0) { throw "Managed weekly update failed for $shape." }
    $updated = Join-Path $proof 'updated.mpp'
    dotnet $verifier weekly-update-native-payload-proof $beforeMpp $afterMpp $updated
    if ($LASTEXITCODE -ne 0) { throw "Native payload comparison failed for $shape." }

    powershell.exe -NoProfile -Sta -File Build/Project/Test-ProjectInteroperability.ps1 `
        -InputPath $updated -OutputPath $application -NativeRoundTrip
    if ($LASTEXITCODE -ne 0) { throw "Microsoft Project reopen failed for $shape." }
    dotnet $verifier weekly-update-readback $afterXml (Join-Path $application 'reexport.xml')
    if ($LASTEXITCODE -ne 0) { throw "Microsoft Project readback differs for $shape." }
}
```

The payload check compares the mapped dependency and timing slots with the independently edited producer MPP and checks all other compound-stream payload bytes against the original. The application opens and saves the OfficeIMO file, reopens its own native save, and exports XML. The final comparison checks milestone and project finish dates, free and total float, assignment work, baseline values, and timephased work intervals. The split case also checks that the original work interruption survives.

To regenerate the synthetic producer MPPs, use `powershell.exe -NoProfile -Sta -File Build/Project/New-ProjectWeeklyUpdateFixtures.ps1 -OutputPath <new-directory>`. Export paired XML with `Test-ProjectInteroperability.ps1` without `-NativeRoundTrip`. The managed and payload checks run against checked-in fixtures without launching Microsoft Project.

## Report verification

```powershell
dotnet run --project Sources/OfficeIMO.Project.ReportVerification -c Release -- `
    ./artifacts/project/reports ./fonts/Arial.ttf
pwsh -NoProfile -Sta -File Build/Project/Test-ProjectReportInteroperability.ps1 `
    -InputDirectory ./artifacts/project/reports -OutputDirectory ./artifacts/project/report-readback
```

Supply a font file you are entitled to use. The report verifier creates all portable layouts, small/large/empty cases, PDF/SVG/PNG/HTML output, mapped CSV/Excel data, and editable Office reports. It checks PDF page counts and native package validity. The interoperability script requires installed Word, PowerPoint, and Excel; it opens the reports read-only with macros disabled and exports application PDFs and PowerPoint images. Use `-Applications` to select a subset. It refuses to run while an Office application is already open so it cannot close a user's session. Inspect the generated images and representative pages; successful package loading alone does not establish visual fidelity. Repeat against the `large-native` input subdirectory for long labels and pagination.

`New-ProjectAdvancedFixtures.ps1` and `New-ProjectOutlineFixture.ps1` generate additional producer evidence for assignment calculations, custom fields, and outline codes. The committed [advanced fixture manifest](../../Sources/OfficeIMO.Project.Tests/Fixtures/Project2024Advanced/manifest.json) and adjacent README identify application-created recurrence, split, and external-project cases.

## Offline schema

Use the Microsoft Project 2013 SDK's `Documentation/Schemas/Project Client/mspdi_pj15.xsd`. Supply the local file path; the verifier does not download schemas or resolve imports over the network. The schema is Microsoft content and is not redistributed here. Its namespace differs from actual Project application exports, so the verifier reports an explicit namespace-only alias when needed. A successful check qualifies the selected authored subset, not every Project 2024 extension.

## Scale measurements

```powershell
Import-Module PSPublishModule
$result = Invoke-BenchmarkSuite -Path Build/Project/project-xml.benchmark.ps1
$result.Summary | Format-Table Scenario, Status, MedianMs, FailureCount
if ($result.Summary | Where-Object { $_.FailureCount -gt 0 -or $_.MedianMs -gt 30000 }) {
    throw 'A Project lifecycle validation or runtime budget failed.'
}
```

The suite uses one warmup and three measured iterations, rotated order, and no discarded outliers. Generation is excluded; process startup and independent readback are included. Allocation covers load/edit/save, while peak working set covers the whole child process. Correctness checks validate identities, assignment counts, edited values, relationships, and interval counts before results are accepted. The suite checks 2 GiB peak process memory and 4 GiB allocation limits; the invocation above checks the 30-second median runtime budget.

Record CPU topology, affinity, priority, power mode, SDK/runtime, input hashes, and the candidate revision with retained evidence. Do not compare timings from unrelated CPU/power configurations as if they were equivalent. Synthetic scale inputs do not represent all opaque structures in real MPP/XML exports.

`Invoke-BenchmarkSuite -Path Build/Project/project-schedule.benchmark.ps1` measures startup, graph creation, calculation, and independent validation for 1,000/10,000/100,000 tasks. Each one-minute task has up to four predecessors; a closed-form working week checks each task UID, start, finish, critical flag and zero total float. CalculationMs and CalculationAllocatedBytes cover calculation only. PeakWorkingSetBytes covers the child process. Use `schedule-scale 100000 cancel` separately to check the five-second cancellation-response budget.

`Invoke-BenchmarkSuite -Path Build/Project/project-save.benchmark.ps1 -OutputRoot <scratch-directory>` measures an explicit `AssessSave` followed by an edited `Save` under strict loss policy for XML and MPP14 projects with 1,000 or 10,000 tasks each. Each task has a work assignment. `OperationMs` and `OperationAllocatedBytes` cover assessment and save. Input preparation, replay and output reopening are excluded. A second load from the same input repeats the edit without a prior assessment and must produce identical bytes. The outer duration and peak working set cover the child process. Reopening verifies task and assignment identities, the edited name, and total work. Build `OfficeIMO.Project.Verification` in Release first; use `save-scale 1000 Xml` or `save-scale 1000 Mpp14` for a direct smoke run.

`Invoke-BenchmarkSuite -Path Build/Project/project-weekly-update.benchmark.ps1 -OutputRoot <scratch-directory>` measures the managed weekly update on the flat and split producer cases. Each sample includes verifier startup, fixture load, preview, apply, strict save, independent expected-value checks, and managed reopen. It validates the saved MPP14, total assignment work, and the expected compact work record shape. Run the [application readback](#weekly-mpp14-dependency-update) to verify the Microsoft Project open and save workflow.

Application readback limitations, native outcomes, and runtime boundaries are listed in [the package support matrix](../../Sources/OfficeIMO.Project/SUPPORT.md). Keep compact reproducible evidence and fixture manifests; remove superseded outputs, SDK extraction files, and scale inputs after validation.

### Native container inventory

Run the same inventory query through a full read and through the metadata reader on one MPP or MPT input.

```powershell
dotnet run -c Release --project Sources/OfficeIMO.Project.Verification -- native-inventory Sources/OfficeIMO.Project.Tests/Fixtures/Project2024/delivery.mpp 50
```

The runner reads the file into memory once and checks generation, producer, storage flags, stream paths, lengths, presentation kinds and stream position on every pass. After three warmups per operation, it reports elapsed time, managed allocations on the calling thread and files per second. The metadata path checks the allocation chains and reads the generation header, project properties and clipboard identifier. The source must be seekable to avoid a whole-file buffer. Use the same input and host when comparing measurements.
