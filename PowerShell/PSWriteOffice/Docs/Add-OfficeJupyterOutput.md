---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Add-OfficeJupyterOutput
## SYNOPSIS
Attaches saved output or supplied console text to a code cell.

## SYNTAX
### Stream (Default)
```powershell
Add-OfficeJupyterOutput -Cell <JupyterCell> -Text <string> [-Stream <string>] [-PassThru] [<CommonParameters>]
```

### Saved
```powershell
Add-OfficeJupyterOutput -Cell <JupyterCell> -Output <JupyterOutput> [-PassThru] [<CommonParameters>]
```

## DESCRIPTION
Attaches saved output or supplied console text to a code cell.

## EXAMPLES

### EXAMPLE 1
```powershell
$cell | Add-OfficeJupyterOutput -Stream stdout -Text 'Lab result'
```


### EXAMPLE 2
```powershell
PS> $notebook = New-OfficeJupyter ./lab.ipynb
try {
    $cell = $notebook | Add-OfficeJupyterCell Code 'Get-Date' -Language PowerShell -PassThru
    $cell | Add-OfficeJupyterOutput -Stream stderr -Text 'No input records'
    $notebook | Save-OfficeJupyter
} finally {
    $notebook | Close-OfficeJupyter
}
```

Save stderr separately from the code source.

## PARAMETERS

### -Cell
Code cell to extend.

```yaml
Type: JupyterCell
Parameter Sets: Stream, Saved
Aliases: None
Possible values:

Required: True
Position: named
Default value: None
Accept pipeline input: True (ByValue)
Accept wildcard characters: False
```

### -Output
Existing saved output to copy to the cell.

```yaml
Type: JupyterOutput
Parameter Sets: Saved
Aliases: None
Possible values:

Required: True
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -PassThru
Return the updated cell.

```yaml
Type: SwitchParameter
Parameter Sets: Stream, Saved
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Stream
Console stream associated with the supplied text.

```yaml
Type: String
Parameter Sets: Stream
Aliases: None
Possible values: stdout, stderr

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Text
Saved text for the stream output.

```yaml
Type: String
Parameter Sets: Stream
Aliases: None
Possible values:

Required: True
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
