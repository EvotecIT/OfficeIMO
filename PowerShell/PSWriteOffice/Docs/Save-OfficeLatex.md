---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Save-OfficeLatex
## SYNOPSIS
Saves an OfficeIMO LaTeX document.

## SYNTAX
### Document (Default)
```powershell
Save-OfficeLatex [-Path] <string> -Document <LatexDocument> [-SaveOptions <LatexSaveOptions>] [-Mode <LatexWriterMode>] [-LineEnding <OfficeLineEnding>] [-AllowLoss] [-ReportVariable <string>] [-PassThru] [-NoClobber] [-WhatIf] [-Confirm] [<CommonParameters>]
```

## DESCRIPTION
Saves an OfficeIMO LaTeX document.

## EXAMPLES

### EXAMPLE 1
```powershell
PS> $document = Open-OfficeLatex -Path .\Article.tex
$document | Save-OfficeLatex -Path .\Article-normalized.tex -Mode Canonical
```


### EXAMPLE 2
```powershell
PS> $doc = Open-OfficeLatex -Path .\paper.tex
Save-OfficeLatex -Document $doc -Path .\review\paper.tex -Mode Canonical -LineEnding LF -PassThru
```

Saves a normalized copy next to the source with LF line endings.

## PARAMETERS

### -AllowLoss
Accept the content loss the save reports. Without it, a save that would lose content is refused.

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

### -Document
LaTeX document to save.

```yaml
Type: LatexDocument
Parameter Sets: Document
Aliases: None
Possible values:

Required: True
Position: named
Default value: None
Accept pipeline input: True (ByValue)
Accept wildcard characters: False
```

### -LineEnding
Canonical line ending: LF, CRLF, or CR. Omit it to retain the source preference.

```yaml
Type: OfficeLineEnding
Parameter Sets: Document
Aliases: None
Possible values: LF, CRLF, CR

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Mode
Writer mode. Preserve retains unchanged source; Canonical normalizes output.

```yaml
Type: LatexWriterMode
Parameter Sets: Document
Aliases: None
Possible values: Preserve, Canonical

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -NoClobber
Refuse to replace an existing file. Without it the save replaces the file.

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

### -PassThru
Return the saved file as a FileInfo. The command writes nothing to the pipeline without this switch.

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

### -Path
Destination path.

```yaml
Type: String
Parameter Sets: Document
Aliases: None
Possible values:

Required: True
Position: 0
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
Parameter Sets: Document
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
Type: LatexSaveOptions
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

- `OfficeIMO.Latex.LatexDocument`

## OUTPUTS

- `System.IO.FileInfo`

## RELATED LINKS

- None
