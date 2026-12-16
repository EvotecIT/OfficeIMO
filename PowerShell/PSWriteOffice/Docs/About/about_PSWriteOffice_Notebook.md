---
topic: about_PSWriteOffice_Notebook
schema: 1.0.0
---
# about_PSWriteOffice_Notebook

## Short Description

Open, edit, run, and export notebooks and their saved results.

## Long Description

Open-OfficeJupyter returns a live notebook. Use Get-OfficeJupyterCell and
Get-OfficeJupyterOutput to inspect its ordered cells and saved outputs.
Cell and output positions start at 1. Move-OfficeJupyterCell takes the
destination's final position. Close-OfficeJupyter releases the live document.
New-OfficeJupyter and Open-OfficeJupyter also take a content block: the cell
commands inside it use that notebook, and the .ipynb file is saved when the
block ends.

Use Save-OfficeJupyter to write .ipynb. For an imported source, give the
destination explicitly. Use Export-OfficeJupyter with a live notebook to
write its PowerShell source, or with a saved structured output to write CSV
or Excel, with a conversion report. Use -FailOnLoss to reject a script export
with fidelity losses. Use Convert-OfficeDocument to render a notebook as PDF,
HTML, Markdown or Word. File publishing commands support -WhatIf and -NoClobber.

Open-OfficeJupyter recognizes .ipynb, .qmd, .rmd, .nb.html, .deepnote, and
.zpln. Use -Format for Polyglot .dib, Jupytext percent scripts, ordinary
Markdown, PowerShell scripts and Zeppelin JSON. Supply -CompanionPath for
Jupytext if saved results should be retained from a verified .ipynb.
Supply -DeepnoteNotebookId to select a notebook in a multi-notebook file.
Resource limits apply when opening native notebooks and companions.
Use -LoadOptions @{ RequireValidStructure = $true } to reject malformed
nbformat 4 structure on open. The default save rejects malformed fields
even with -AllowLoss. Repair invalid fields before saving, or use
-PreserveMalformedSource with a separate -Path and -NoClobber to retain
those fields in an archival copy.

For Markdown export, -PreserveMarkdownSource keeps the spelling,
whitespace, HTML and links in Markdown cells. This mode reports omitted
notebook-local attachment data. Use the default export to embed it.

For HTML export, -IncludeInteractiveWidgets enables supported saved
controls and client-side links. Notebook cells and custom widget code
stay inert. The conversion report identifies unsupported saved views.

Use -IncludeInteractiveCharts with an HTML destination to zoom and pan
supported saved charts and inspect their data values. The charts work
offline. Unsupported specifications use an available static fallback.

The PowerShell script profile opens an ordinary .ps1 as one code cell.
Scripts exported by OfficeIMO include comment markers for code and
Markdown cells. The export report identifies content that a script cannot
carry, including saved results and cells in other languages. Notebook
import and export operate on stored data without executing cells.

Use Invoke-OfficeJupyter to run trusted PowerShell cells. Each notebook
runs in one PowerShell session, so later cells can use variables and
functions defined by earlier cells. By default, the session uses a new
runspace in the calling PowerShell process. Use -Isolation Process or
-PowerShellPath to start a separate process. Select cells by position,
starting at 1, with -CellIndex. Use -IncludeUnspecifiedLanguage for cells
without a language.

The report includes the updated notebook. Use -OutputPath to write its
saved outputs and execution counts to .ipynb. -StreamOutput emits live
records ahead of the report. By default, each cell has 60 seconds to run.
Use -TimeoutSeconds to change the limit. A timeout ends the notebook
session and preserves output already captured. In Runspace mode, a cell
blocked in an uninterruptible call may keep running after the timeout is
reported. In Process mode, interruption requests worker termination and
attempts to stop processes the worker started.

## Examples


```powershell
$report = Invoke-OfficeJupyter -LiteralPath ./lab.ipynb -OutputPath ./executed.ipynb -NoClobber
try {
$report.Cells
}
finally {
$report.Notebook | Close-OfficeJupyter
}
```

```powershell
$source = Open-OfficeJupyter -Path ./lab.py -Format JupytextPercent -CompanionPath ./lab.ipynb -FailOnLoss
try {
$source | Save-OfficeJupyter -Path ./reviewed.ipynb
}
finally {
$source | Close-OfficeJupyter
}
```

```powershell
$notebook = New-OfficeJupyter
try {
$notebook | Add-OfficeJupyterCell -Kind Markdown -Source '# Lab'
$notebook | Add-OfficeJupyterCell -Kind Code -Language PowerShell -Source 'Get-Date'
$notebook | Export-OfficeJupyter -Path ./lab.ps1 -FailOnLoss
}
finally {
$notebook | Close-OfficeJupyter
}
```

```powershell
$notebook = Open-OfficeJupyter -Path ./lab.ipynb
try {
$tableMime = 'application/vnd.dataresource+json'
$notebook | Get-OfficeJupyterCell -Index 2 |
Get-OfficeJupyterOutput |
Where-Object {
if (-not $_.Data.ContainsKey($tableMime)) { return $false }
$resource = $_.Data[$tableMime]
$schema = $fields = $rows = $resource
if ($resource.ValueKind -ne 'Object' -or
-not $resource.TryGetProperty('schema', [ref]$schema) -or $schema.ValueKind -ne 'Object' -or
-not $schema.TryGetProperty('fields', [ref]$fields) -or $fields.ValueKind -ne 'Array' -or
$fields.GetArrayLength() -eq 0 -or
-not $resource.TryGetProperty('data', [ref]$rows) -or $rows.ValueKind -ne 'Array' -or
$rows.GetArrayLength() -eq 0) { return $false }
foreach ($row in $rows.EnumerateArray()) {
if ($row.ValueKind -ne 'Object') { return $false }
}
$true
} |
Select-Object -First 1 |
Export-OfficeJupyter -Path ./results.xlsx
}
finally {
$notebook | Close-OfficeJupyter
}
```

That last example exports the first saved inline table with rows in the
third cell. It skips file references and tables without rows. The exporter
validates the schema and cell values. Use a .csv or .xlsx destination.

## See Also

Open-OfficeJupyter
Invoke-OfficeJupyter
Get-OfficeJupyterCell
Get-OfficeJupyterOutput
Save-OfficeJupyter
Export-OfficeJupyter
Convert-OfficeDocument
