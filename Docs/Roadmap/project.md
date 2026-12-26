# Microsoft Project

Open work for reading, editing, scheduling and writing Project files. The [operation matrix](../../Sources/OfficeIMO.Project/SUPPORT.md) lists supported file versions, calculations and limits, and the [Project guide](../officeimo.project-guide.md) shows how to use them.

## Calendars and scheduling

- **P03 calendar exceptions**: Support recurring calendar exceptions in the remaining native file versions, and XML exceptions whose repeated date rows carry extension data.
- **P03 rule combinations**: Compare more combinations of dependencies, constraints, deadlines, summaries, manual tasks and slack with Microsoft Project before removing their warnings. Calculation must not change the document, and outdated results must be rejected.
- **P03 native scheduling data**: Decode remaining native splits, contours, leveling and external-task records, so calculation either uses them or rejects them clearly.

## Reading modern MPP files

- **P04 work, rates and custom fields**: Read more [MPP14 remaining-work layouts](../../Sources/OfficeIMO.Project/SUPPORT.md#mpp14-milestone-lag-updates), rate layouts, enterprise and custom lookups, formula data and other fields. Time-based series stay compact and within size limits.
- **P04 more producers**: Test files from Project versions and builds beyond Project 2024, and damaged files. Compare values with Project's own exports, and check that unchanged files keep their bytes.
- **P04 embedded and protected content**: List more view records, embedded objects, VBA projects and signatures without running them, and give a clear message for more kinds of protected files.

## Editing and creating MPP files

- **P05 more fields**: Write the remaining baseline values, rates, work curves, lookups and formula data that are rejected or reported as omitted today.
- **P05 structural edits**: Update views, auxiliary references and calculation caches with task and schedule changes, so more edits save without loss. Warnings stay until independent reopening confirms the result.
- **P05 new files and templates**: Test new files, templates and XML conversion with more Project builds and richer documents, and check the application-wide `Global.mpt` separately. Project must open and resave the files without repair.

## Older Project files and MPX

- **P06 older MPP versions**: Support more files from older Project versions, including Project 98 external variable storage and each version's time-based records.
- **P06 opening in older applications**: Check MPP8, MPT8 and MPX output in the applications that used those formats, and cover more [localized MPX](../../Sources/OfficeIMO.Project.Tests/Fixtures/MpxLocalized/README.md) units and dialects.
- **P06 conversion fidelity**: Carry over notes, rates, formulas, lookups and work curves between file versions as they become supported. Loss is reported before writing until reopening confirms each mapping.

## Platforms

- **P10 realistic schedules**: Test sanitized real-life schedules with views, enterprise lookups, formulas and external projects, plus independently produced files for each supported Project version.
- **P10 desktop and mobile file access**: Check opening, cancelling and saving copies with Linux desktop portals, real storage providers, Mac, iPad and iPhone devices, and test file formats beyond MPP14 in the iOS simulator.
- **P10 workbench and browser**: Extend the [workbench and browser checks](../../Sources/OfficeIMO.Project/SUPPORT.md#runtime-and-scale) to each user action, and state engine support separately from app availability.
- **P10 packages**: Test installed packages on each supported framework and system, with trimming, NativeAOT and a browser run where supported.
- **P10 damaged input and failed saves**: Cover cancellation, memory limits, truncated files, cyclic references, deep nesting, overflow and interrupted writes for each file format and operation.

## Speed and documentation

- **P10 performance**: Extend the [Project measurements](../../Build/Project/README.md) with speed, memory, output size, cancellation and repeatable output for native files and scheduling. Compared tools must do equivalent work, and slower results stay visible.
- **P10 examples and limits**: Complete the package examples, operation tables, security limits and conversion messages, and check install examples against published versions.
