# Microsoft Office legacy binary oracle

These original workshop-inventory documents were produced by Microsoft 365
desktop apps (x64, version 16.0, executable build 16.0.20625.20142). Each app
saved its own binary format and reopened the file read-only. The adjacent JSON
files are the observations from those read-only reopens.

| Fixture | Native observations |
| --- | --- |
| `Workshop.doc` | Body text, a 2-by-2 table, an embedded PNG and a PAGE footer field |
| `Workshop.xls` | Text and numeric cells, a SUM formula and cached result, an embedded PNG and a column chart |
| `Workshop.ppt` | Text, a 2-by-2 table, an embedded PNG and speaker notes |

Run `Build/New-LegacyOfficeOracle.ps1 -OutputDirectory <fresh-directory>`
from Windows PowerShell with desktop Office installed. Select the producers
with the existing `OFFICEIMO_RUN_LEGACY_DOC_COM_VALIDATION`,
`OFFICEIMO_RUN_LEGACY_XLS_COM_VALIDATION` and
`OFFICEIMO_RUN_LEGACY_PPT_COM_VALIDATION` switches set to `1`. The generator
creates its two-color PNG in memory and saves it to the output directory for
insertion into each document. The checked-in files retain the exact bytes
saved by each app.

The portable tests compare imported and converted content to the native
observations. The XLS chart remains a projection gap. Strict conversion
reports the omitted chart and refuses to write the destination. With
explicit loss permission, conversion yields editable cells and the embedded
picture with a chart omission in the report.
