---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Get-OfficeJupyterCell
## SYNOPSIS
Streams notebook cells in document order, optionally by position or cell kind.

## SYNTAX
### __AllParameterSets
```powershell
Get-OfficeJupyterCell [-Document <JupyterDocument>] [-Index <Int32>] [-Kind <JupyterCellKind>] [<CommonParameters>]
```

## DESCRIPTION
Streams notebook cells in document order, optionally by position or cell kind.

## EXAMPLES

### EXAMPLE 1
```powershell
$notebook | Get-OfficeJupyterCell -Kind Code | Get-OfficeJupyterOutput
```


### EXAMPLE 2
```powershell
PS> $notebook = Open-OfficeJupyter ./analysis.ipynb
try {
    $notebook | Get-OfficeJupyterCell -Kind Code | Get-OfficeJupyterOutput
} finally {
    $notebook | Close-OfficeJupyter
}
```

Read results in notebook order while the document is open.

## PARAMETERS

### -Document
Live notebook containing the cells; omission uses the notebook of the enclosing New-OfficeJupyter or Open-OfficeJupyter block.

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
Cell position, starting at 1. Omit to enumerate the notebook.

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

### -Kind
Optional cell-kind filter.

```yaml
Type: JupyterCellKind
Parameter Sets: __AllParameterSets
Aliases: None
Possible values: Unknown, Markdown, Code, Raw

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

- `OfficeIMO.Jupyter.JupyterCell`

## RELATED LINKS

- None
