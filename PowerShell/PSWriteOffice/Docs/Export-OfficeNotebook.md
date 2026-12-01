---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Export-OfficeNotebook
## SYNOPSIS
Exports a live notebook or a selected saved structured output, returning the conversion report.

## SYNTAX
### Document (Default)
```powershell
Export-OfficeNotebook [-Path] <string> -Document <NotebookDocument> [-IncludeCode] [-IncludeOutputs] [-IncludeExecutionCounts] [-PreserveMarkdownSource] [-IncludeInteractiveWidgets] [-IncludeInteractiveCharts] [-Title <string>] [-Author <string>] [-FailOnLoss] [-NoClobber] [-WhatIf] [-Confirm] [<CommonParameters>]
```

### SavedTable
```powershell
Export-OfficeNotebook [-Path] <string> -Output <NotebookOutput> [-NoClobber] [-WhatIf] [-Confirm] [<CommonParameters>]
```

## DESCRIPTION
Use .pdf, .html, .md, .docx or .ps1 for live notebooks. Pipe a saved structured table to write .csv or .xlsx. The command never runs cells and preserves an existing destination if conversion fails.

## EXAMPLES

### EXAMPLE 1
```powershell
$notebook | Export-OfficeNotebook -Path ./lab.pdf -IncludeCode:$false -Title 'Lab report'
```


### EXAMPLE 2
```powershell
$tableMime = 'application/vnd.dataresource+json'
$notebook | Get-OfficeNotebookCell -Index 2 | Get-OfficeNotebookOutput |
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
    Export-OfficeNotebook -Path ./results.xlsx
```

This example skips file references and tables without rows. The exporter validates the schema and cell values.

### EXAMPLE 3
```powershell
$notebook | Export-OfficeNotebook -Path ./lab.ps1 -FailOnLoss
```


## PARAMETERS

### -Author
Optional author for a rendered document.

```yaml
Type: String
Parameter Sets: Document
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Document
Live notebook to export to a document or a PowerShell script.

```yaml
Type: NotebookDocument
Parameter Sets: Document
Aliases: None
Possible values:

Required: True
Position: named
Default value: None
Accept pipeline input: True (ByValue)
Accept wildcard characters: False
```

### -FailOnLoss
Reject a notebook export that reports fidelity loss before publishing a file.

```yaml
Type: SwitchParameter
Parameter Sets: Document
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -IncludeCode
Include code in a rendered document. Enabled by default. Use -IncludeCode:$false to omit it.

```yaml
Type: SwitchParameter
Parameter Sets: Document
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -IncludeExecutionCounts
Include saved execution counts in a rendered document. Enabled by default.

```yaml
Type: SwitchParameter
Parameter Sets: Document
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -IncludeInteractiveCharts
Enable zoom, pan and saved data inspection in supported offline HTML charts.

```yaml
Type: SwitchParameter
Parameter Sets: Document
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -IncludeInteractiveWidgets
Include supported, interactive saved-state widgets in a standalone HTML export.

```yaml
Type: SwitchParameter
Parameter Sets: Document
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -IncludeOutputs
Include saved outputs in a rendered document. Enabled by default.

```yaml
Type: SwitchParameter
Parameter Sets: Document
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -NoClobber
Refuse to replace an existing destination.

```yaml
Type: SwitchParameter
Parameter Sets: Document, SavedTable
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Output
Selected saved output containing an inline structured data resource.

```yaml
Type: NotebookOutput
Parameter Sets: SavedTable
Aliases: None
Possible values:

Required: True
Position: named
Default value: None
Accept pipeline input: True (ByValue)
Accept wildcard characters: False
```

### -Path
Output path. The extension selects the format.

```yaml
Type: String
Parameter Sets: Document, SavedTable
Aliases: None
Possible values:

Required: True
Position: 0
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -PreserveMarkdownSource
Preserve exact Markdown cell source in a Markdown export. Cell-local attachments are omitted with a report.

```yaml
Type: SwitchParameter
Parameter Sets: Document
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Title
Optional title for a rendered document.

```yaml
Type: String
Parameter Sets: Document
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### CommonParameters
This cmdlet supports the common parameters: -Debug, -ErrorAction, -ErrorVariable, -InformationAction, -InformationVariable, -OutVariable, -OutBuffer, -PipelineVariable, -Verbose, -WarningAction, and -WarningVariable. For more information, see [about_CommonParameters](http://go.microsoft.com/fwlink/?LinkID=113216).

## INPUTS

- `OfficeIMO.Notebook.NotebookDocument`
- `OfficeIMO.Notebook.NotebookOutput`

## OUTPUTS

- `OfficeIMO.OfficeConversionReport`

## RELATED LINKS

- None
