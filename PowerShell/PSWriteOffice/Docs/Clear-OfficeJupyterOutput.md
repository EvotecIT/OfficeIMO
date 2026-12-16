---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Clear-OfficeJupyterOutput
## SYNOPSIS
Clears a code cell's saved outputs and optionally its execution count.

## SYNTAX
### __AllParameterSets
```powershell
Clear-OfficeJupyterOutput -Cell <JupyterCell> [-ExecutionCount] [-PassThru] [-WhatIf] [-Confirm] [<CommonParameters>]
```

## DESCRIPTION
Notebook metadata, including saved widget state, is preserved. Review the notebook source and metadata before sharing.

## EXAMPLES

### EXAMPLE 1
```powershell
$notebook | Get-OfficeJupyterCell -Kind Code | Clear-OfficeJupyterOutput -ExecutionCount
$notebook | Save-OfficeJupyter -Path ./notebook-without-outputs.ipynb
```


### EXAMPLE 2
```powershell
PS> $notebook = Open-OfficeJupyter ./analysis.ipynb
try {
    $cell = $notebook | Get-OfficeJupyterCell -Index 1
    $cell | Clear-OfficeJupyterOutput -ExecutionCount
    $notebook | Save-OfficeJupyter ./clean.ipynb
} finally {
    $notebook | Close-OfficeJupyter
}
```

Clean a code cell and save a separate notebook.

## PARAMETERS

### -Cell
Code cell containing the saved outputs.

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
Also clear the code cell's saved execution count.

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

### CommonParameters
This cmdlet supports the common parameters: -Debug, -ErrorAction, -ErrorVariable, -InformationAction, -InformationVariable, -OutVariable, -OutBuffer, -PipelineVariable, -Verbose, -WarningAction, and -WarningVariable. For more information, see [about_CommonParameters](http://go.microsoft.com/fwlink/?LinkID=113216).

## INPUTS

- `OfficeIMO.Jupyter.JupyterCell`

## OUTPUTS

- `OfficeIMO.Jupyter.JupyterCell`

## RELATED LINKS

- None
