# Localized MPX input

These synthetic MPX 4.0 schedules use the OfficeIMO Project example plan. MPXJ 16.7.0 read Delivery.xml and produced the five ANSI files with its MPX writer and locale defaults. The fixtures are distributed under the repository license.

Generate another set using the [independent verifier](../../../OfficeIMO.Project.IndependentVerification/README.md) with a new output directory.

```powershell
dotnet run -c Release --project Sources/OfficeIMO.Project.IndependentVerification -- localized-mpx ./Delivery.xml ./localized
```

German, French, Italian, Portuguese and Spanish use paired text and numeric task tables. Name and outline level headings identify the vocabulary. The qualified values are yes/no flags, working and elapsed minutes through months, all eight constraint types, ten priority classes and the abbreviated German weekdays. Italian uses r for minutes in the signed slack fields. A single predecessor ID remains unambiguous when decimal and list separators match. Compound dependency expressions using those separators remain opaque.

The Build task starts on 8 October 2026 after Design. Engineer supplies 20 hours at 50%. Unchanged saves retain the original bytes. Edited files use English values. Independent MSPDI exports of the renamed task retain predecessor 2 and the same work and units.

The Constraints subdirectory uses the [Project 2024 constraints export](../Project2024Semantics/constraints.xml). In a temporary XML copy, set the Priority for task UIDs 1 through 10 to the UID multiplied by 100. Run the same localized-mpx command with that file. Tasks 5 through 12 cover constraints 0 through 7, with date-only values for October 9 where applicable. Independent MPXJ exports after renaming UID 2 to Review retain all ten priority classes and the constraint types. The MPX date fields do not carry the original XML times.

The Units files use ten tasks with UIDs 3–12, each with a 40-hour XML duration and a DurationFormat matching its UID. MPXJ writes elapsed days, weeks and months as 1.67, 0.24 and 0.06 respectively. These rounded MPX values determine the imported durations. Italian m means months and r means minutes. French places its elapsed marker after the unit. After the UID 3 rename, independent MPXJ readback of all five English rewrites retained the ten duration formats and the durations represented by the MPX values.

The Swedish sample declares matching group and decimal separators. The Russian and Chinese samples declare unsupported code pages. These samples are excluded from the input profile. The independent reader does not establish Microsoft Project 98 compatibility.
