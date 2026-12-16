---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Remove-OfficeJupyterCell
## SYNOPSIS
Removes a cell from a live notebook.

## SYNTAX
### __AllParameterSets
```powershell
Remove-OfficeJupyterCell [-Index] <int> [-Document <JupyterDocument>] [-PassThru] [-WhatIf] [-Confirm] [<CommonParameters>]
```

## DESCRIPTION
Removes a cell from a live notebook.

## EXAMPLES

### EXAMPLE 1
```powershell
$notebook | Remove-OfficeJupyterCell -Index 1 -WhatIf
```


### EXAMPLE 2
```powershell
PS> $notebook = Open-OfficeJupyter ./analysis.ipynb
try {
    $notebook | Remove-OfficeJupyterCell -Index 1 -Confirm:$false
    $notebook | Save-OfficeJupyter ./reviewed.ipynb
} finally {
    $notebook | Close-OfficeJupyter
}
```

Remove an introductory cell and save the remaining cells in a new file.

## PARAMETERS

### -Document
Live notebook containing the cell; omission uses the notebook of the enclosing New-OfficeJupyter or Open-OfficeJupyter block.

```yaml
Type: JupyterDocument
Parameter Sets: __AllParameterSets
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: True (ByValue)
Accept wildcard characters: False
```

### -Index
Position of the cell to remove, starting at 1.

```yaml
Type: Int32
Parameter Sets: __AllParameterSets
Aliases: None
Possible values:

Required: True
Position: 0
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -PassThru
Return the updated document.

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

- `OfficeIMO.Jupyter.JupyterDocument`

## OUTPUTS

- `OfficeIMO.Jupyter.JupyterDocument`

## RELATED LINKS

- None
