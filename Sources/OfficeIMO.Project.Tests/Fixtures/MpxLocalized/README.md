# Localized MPX input

These synthetic MPX 4.0 schedules use the OfficeIMO Project example plan. MPXJ 16.7.0 read Delivery.xml and produced the five ANSI files with its MPX writer and locale defaults. The fixtures are distributed under the repository license.

Generate another set using the [independent verifier](../../../OfficeIMO.Project.IndependentVerification/README.md) with a new output directory.

```powershell
dotnet run -c Release --project Sources/OfficeIMO.Project.IndependentVerification -- localized-mpx ./Delivery.xml ./localized
```

German, French, Italian, Portuguese and Spanish use paired text and numeric task tables. Name and outline level headings identify the vocabulary. The qualified values are yes/no flags, hours, days, the as-soon-as-possible constraint and the abbreviated German weekdays. A single predecessor ID remains unambiguous when decimal and list separators match. Compound dependency expressions using those separators remain opaque.

The Build task starts on 8 October 2026 after Design. Engineer supplies 20 hours at 50%. Unchanged saves retain the original bytes. Edited files use English values. Independent MSPDI exports of the renamed task retain predecessor 2 and the same work and units.

The Swedish sample declares matching group and decimal separators. The Russian and Chinese samples declare unsupported code pages. These samples are excluded from the input profile. The independent reader does not establish Microsoft Project 98 compatibility.
