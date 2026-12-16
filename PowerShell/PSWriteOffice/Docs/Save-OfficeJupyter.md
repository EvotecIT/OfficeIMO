---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Save-OfficeJupyter
## SYNOPSIS
Atomically saves a live notebook as .ipynb and leaves it open for further editing.

## SYNTAX
### __AllParameterSets
```powershell
Save-OfficeJupyter [[-Path] <string>] -Document <JupyterDocument> [-SaveOptions <JupyterSaveOptions>] [-AllowLoss] [-PreserveMalformedSource] [-ReportVariable <string>] [-PassThru] [-NoClobber] [-WhatIf] [-Confirm] [<CommonParameters>]
```

## DESCRIPTION
Atomically saves a live notebook as .ipynb and leaves it open for further editing.

## EXAMPLES

### EXAMPLE 1
```powershell
$notebook | Save-OfficeJupyter -Path ./updated.ipynb -NoClobber -PassThru
```


### EXAMPLE 2
```powershell
$notebook | Save-OfficeJupyter -Path ./archive.ipynb -NoClobber -PreserveMalformedSource
```


## PARAMETERS

### -AllowLoss
Accept loss reported when normalizing the source to Jupyter notebook format. Structure validation still applies. Repair invalid fields such as malformed root metadata before saving, or use -PreserveMalformedSource to keep them in an archival copy.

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

### -Document
Live notebook to save.

```yaml
Type: JupyterDocument
Parameter Sets: __AllParameterSets
Aliases: None
Possible values:

Required: True
Position: named
Default value: None
Accept pipeline input: True (ByValue)
Accept wildcard characters: False
```

### -NoClobber
Refuse to replace an existing file. Without it the save replaces the file.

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
Return the saved file as a FileInfo. The command writes nothing to the pipeline without this switch.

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

### -Path
.ipynb destination. Omission uses the path associated with a native notebook at creation or open time.

```yaml
Type: String
Parameter Sets: __AllParameterSets
Aliases: None
Possible values:

Required: False
Position: 0
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -PreserveMalformedSource
Keep malformed source fields. For a separate archival copy, supply a new -Path and use -NoClobber. External Jupyter tools may reject the output.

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

### -ReportVariable
Name of a variable that receives the save report, without the dollar sign. It is set in the scope that calls the command and
holds the report itself for one document, or an array in pipeline order for several. A save refused because it would lose
content also stores its report, and a save that fails for another reason sets it to $null. Nothing is stored with -WhatIf.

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

### -SaveOptions
Save options, or a hashtable of their properties. Parameters given explicitly override them.

```yaml
Type: JupyterSaveOptions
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

- `System.IO.FileInfo`

## RELATED LINKS

- None
