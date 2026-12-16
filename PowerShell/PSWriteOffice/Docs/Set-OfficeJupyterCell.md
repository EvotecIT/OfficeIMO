---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Set-OfficeJupyterCell
## SYNOPSIS
Updates cell text or a saved code-cell execution count without running code.

## SYNTAX
### __AllParameterSets
```powershell
Set-OfficeJupyterCell -Cell <JupyterCell> [-Source <string>] [-ExecutionCount <Int32>] [-PassThru] [<CommonParameters>]
```

## DESCRIPTION
Supply -Source, -ExecutionCount, or both. Use -ExecutionCount $null to clear the saved count.

## EXAMPLES

### EXAMPLE 1
```powershell
$notebook | Get-OfficeJupyterCell -Index 2 | Set-OfficeJupyterCell -Source 'Get-Date' -ExecutionCount $null
```

The second cell must be a code cell.

### EXAMPLE 2
```powershell
PS> $notebook = New-OfficeJupyter ./lab.ipynb
try {
    $cell = $notebook | Add-OfficeJupyterCell Code 'Get-Date' -Language PowerShell -PassThru
    $cell | Set-OfficeJupyterCell -ExecutionCount 1
    $notebook | Save-OfficeJupyter
} finally {
    $notebook | Close-OfficeJupyter
}
```

Set the count on a new PowerShell cell before saving.

## PARAMETERS

### -Cell
Cell to edit. Keep its notebook open until the edit is complete.

```yaml
Type: JupyterCell
Parameter Sets: __AllParameterSets
Aliases: None
Possible values:

Required: True
Position: named
Default value: None
Accept pipeline input: True (ByValue)
Accept wildcard characters: False
```

### -ExecutionCount
Saved execution count for a code cell. Supply $null to clear it.

```yaml
Type: Int32
Parameter Sets: __AllParameterSets
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -PassThru
Return the updated cell.

```yaml
Type: SwitchParameter
Parameter Sets: __AllParameterSets
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Source
Replacement cell text.

```yaml
Type: String
Parameter Sets: __AllParameterSets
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

- `OfficeIMO.Jupyter.JupyterCell`

## OUTPUTS

- `OfficeIMO.Jupyter.JupyterCell`

## RELATED LINKS

- None
