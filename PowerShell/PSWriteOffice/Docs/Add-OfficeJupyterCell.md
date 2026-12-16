---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Add-OfficeJupyterCell
## SYNOPSIS
Appends a Markdown, code, or raw cell to a live notebook.

## SYNTAX
### __AllParameterSets
```powershell
Add-OfficeJupyterCell [-Kind] <JupyterCellKind> [-Source] <string> [-Document <JupyterDocument>] [-Language <string>] [-PassThru] [<CommonParameters>]
```

## DESCRIPTION
Appends a Markdown, code, or raw cell to a live notebook.

## EXAMPLES

### EXAMPLE 1
```powershell
$cell = $notebook | Add-OfficeJupyterCell -Kind Code -Language PowerShell -Source 'Get-Date' -PassThru
```


### EXAMPLE 2
```powershell
PS> $notebook = New-OfficeJupyter ./lab.ipynb
try {
    $notebook | Add-OfficeJupyterCell Code 'Get-Date' -Language PowerShell
    $notebook | Save-OfficeJupyter
} finally {
    $notebook | Close-OfficeJupyter
}
```

Record source in a new notebook and save it.

## PARAMETERS

### -Document
Live notebook to extend; omission uses the notebook of the enclosing New-OfficeJupyter or Open-OfficeJupyter block.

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

### -Kind
Kind of cell to append. The cmdlet accepts only Markdown, Code, and Raw. Unknown identifies unsupported kinds read from a notebook.

```yaml
Type: JupyterCellKind
Parameter Sets: __AllParameterSets
Aliases: None
Possible values: Markdown, Code, Raw

Required: True
Position: 0
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Language
Explicit language for a code cell.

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

### -PassThru
Return the appended cell.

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
Cell text, which may be empty.

```yaml
Type: String
Parameter Sets: __AllParameterSets
Aliases: None
Possible values:

Required: True
Position: 1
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
