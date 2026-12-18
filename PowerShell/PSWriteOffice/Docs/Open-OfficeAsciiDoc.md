---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Open-OfficeAsciiDoc
## SYNOPSIS
Parses AsciiDoc files or source text into OfficeIMO's document model, with parser diagnostics on Diagnostics; a content block on a file saves it when the block ends.

## SYNTAX
### Path (Default)
```powershell
Open-OfficeAsciiDoc [-Path] <string[]> [[-Content] <scriptblock>] [-PassThru] [-AllowLoss] [-Show] [-LoadOptions <AsciiDocLoadOptions>] [-SaveOptions <AsciiDocSaveOptions>] [-WhatIf] [-Confirm] [<CommonParameters>]
```

### LiteralPath
```powershell
Open-OfficeAsciiDoc [[-Content] <scriptblock>] -LiteralPath <string[]> [-PassThru] [-AllowLoss] [-Show] [-LoadOptions <AsciiDocLoadOptions>] [-SaveOptions <AsciiDocSaveOptions>] [-WhatIf] [-Confirm] [<CommonParameters>]
```

### Text
```powershell
Open-OfficeAsciiDoc -Text <string> [-LoadOptions <AsciiDocLoadOptions>] [-WhatIf] [-Confirm] [<CommonParameters>]
```

## DESCRIPTION
Parses an AsciiDoc file or source string into OfficeIMO's native document model.

## EXAMPLES

### EXAMPLE 1
```powershell
$document = Open-OfficeAsciiDoc -Path ./guide.adoc
$document.Blocks | Where-Object { $_.GetType().Name -eq 'AsciiDocHeading' }
$document | Close-OfficeAsciiDoc
```


### EXAMPLE 2
```powershell
Open-OfficeAsciiDoc -Path ./guide.adoc { AsciiDocParagraph 'Reviewed.' }
```


## PARAMETERS

### -AllowLoss
Accept content the editing block's save reports as lost.

```yaml
Type: SwitchParameter
Parameter Sets: Path, LiteralPath
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Content
An optional editing block for a file; the file is saved when it ends. Omission returns the live document.

```yaml
Type: ScriptBlock
Parameter Sets: Path, LiteralPath
Aliases: None
Possible values:

Required: False
Position: 0
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -LiteralPath
Literal AsciiDoc files; accepts FileInfo.FullName and provider PSPath from the pipeline.

```yaml
Type: String[]
Parameter Sets: LiteralPath
Aliases: PSPath, FullName
Possible values:

Required: True
Position: named
Default value: None
Accept pipeline input: True (ByValue, ByPropertyName)
Accept wildcard characters: False
```

### -LoadOptions
Load options, or a hashtable of their properties: parser settings, limits and encoding.

```yaml
Type: AsciiDocLoadOptions
Parameter Sets: Path, LiteralPath, Text
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -PassThru
Return the saved file after a completed editing block.

```yaml
Type: SwitchParameter
Parameter Sets: Path, LiteralPath
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Path
AsciiDoc files, with FileSystem wildcard expansion.

```yaml
Type: String[]
Parameter Sets: Path
Aliases: None
Possible values:

Required: True
Position: 0
Default value: None
Accept pipeline input: False
Accept wildcard characters: True
```

### -SaveOptions
Save options for the editing block, or a hashtable of their properties.

```yaml
Type: AsciiDocSaveOptions
Parameter Sets: Path, LiteralPath
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Show
Open the saved file after a completed editing block.

```yaml
Type: SwitchParameter
Parameter Sets: Path, LiteralPath
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Text
AsciiDoc source text. The document has no file, so it opens without a content block.

```yaml
Type: String
Parameter Sets: Text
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

- `System.String`

## OUTPUTS

- `OfficeIMO.AsciiDoc.AsciiDocDocument`
- `System.IO.FileInfo`

## RELATED LINKS

- None
