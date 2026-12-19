---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Export-OfficeJupyter
## SYNOPSIS
Extracts the PowerShell source of a live notebook to a .ps1 script, or writes a saved structured output to .csv or .xlsx.

## SYNTAX
### Document (Default)
```powershell
Export-OfficeJupyter [-Path] <string> -Document <JupyterDocument> [-FailOnLoss] [-NoClobber] [-ReportVariable <string>] [-PassThru] [-WhatIf] [-Confirm] [<CommonParameters>]
```

### SavedTable
```powershell
Export-OfficeJupyter [-Path] <string> -Output <JupyterOutput> [-NoClobber] [-ReportVariable <string>] [-PassThru] [-WhatIf] [-Confirm] [<CommonParameters>]
```

## DESCRIPTION
The command never runs cells and leaves an existing destination unchanged if the export fails. To render a notebook as PDF, HTML, Markdown or Word, use Convert-OfficeDocument.

## EXAMPLES

### EXAMPLE 1
```powershell
$notebook | Export-OfficeJupyter -Path ./lab.ps1 -FailOnLoss
```


### EXAMPLE 2
```powershell
$notebook | Export-OfficeJupyter -Path ./lab.ps1 -ReportVariable report
$report.Diagnostics
```


### EXAMPLE 3
```powershell
$tableMime = 'application/vnd.dataresource+json'
$notebook | Get-OfficeJupyterCell -Index 3 | Get-OfficeJupyterOutput |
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
```

This example skips file references and tables without rows. The exporter validates the schema and cell values.

## PARAMETERS

### -Document
Live notebook whose PowerShell source is written to a .ps1 script.

```yaml
Type: JupyterDocument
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
Reject a script export that reports fidelity loss before publishing a file.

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
Type: JupyterOutput
Parameter Sets: SavedTable
Aliases: None
Possible values:

Required: True
Position: named
Default value: None
Accept pipeline input: True (ByValue)
Accept wildcard characters: False
```

### -PassThru
Return the written file.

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

### -Path
Output file: .ps1 for a notebook, .csv or .xlsx for a saved structured output.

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

### -ReportVariable
Variable that receives the conversion report.

```yaml
Type: String
Parameter Sets: Document, SavedTable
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

- `OfficeIMO.Jupyter.JupyterDocument`
- `OfficeIMO.Jupyter.JupyterOutput`

## OUTPUTS

- `System.IO.FileInfo`

## RELATED LINKS

- None
