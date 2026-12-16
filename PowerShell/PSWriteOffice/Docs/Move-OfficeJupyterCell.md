---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Move-OfficeJupyterCell
## SYNOPSIS
Moves a cell within a live notebook while keeping its identity and saved content.

## SYNTAX
### __AllParameterSets
```powershell
Move-OfficeJupyterCell [-Index] <int> [-DestinationIndex] <int> [-Document <JupyterDocument>] [-PassThru] [<CommonParameters>]
```

## DESCRIPTION
Moves a cell within a live notebook while keeping its identity and saved content.

## EXAMPLES

### EXAMPLE 1
```powershell
$notebook | Move-OfficeJupyterCell -Index 3 -DestinationIndex 1
```


### EXAMPLE 2
```powershell
PS> $notebook = Open-OfficeJupyter ./analysis.ipynb
try {
    $notebook | Move-OfficeJupyterCell -Index 2 -DestinationIndex 1
    $notebook | Save-OfficeJupyter ./reordered.ipynb
} finally {
    $notebook | Close-OfficeJupyter
}
```

Save the new order to a separate file.

## PARAMETERS

### -DestinationIndex
Final cell position, starting at 1.

```yaml
Type: Int32
Parameter Sets: __AllParameterSets
Aliases: None
Possible values:

Required: True
Position: 1
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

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
Current cell position, starting at 1.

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
