---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Open-OfficeRtf
## SYNOPSIS
Reads RTF files or RTF text into documents that keep their original source, embedded payloads and diagnostics; a content block on a file saves it when the block ends.

## SYNTAX
### Path (Default)
```powershell
Open-OfficeRtf [-Path] <string[]> [[-Content] <scriptblock>] [-PassThru] [-Show] [-LoadOptions <RtfLoadOptions>] [-Untrusted] [-SaveOptions <RtfSaveOptions>] [-WhatIf] [-Confirm] [<CommonParameters>]
```

### LiteralPath
```powershell
Open-OfficeRtf [[-Content] <scriptblock>] -LiteralPath <string[]> [-PassThru] [-Show] [-LoadOptions <RtfLoadOptions>] [-Untrusted] [-SaveOptions <RtfSaveOptions>] [-WhatIf] [-Confirm] [<CommonParameters>]
```

### Text
```powershell
Open-OfficeRtf -Text <string> [-LoadOptions <RtfLoadOptions>] [-Untrusted] [-WhatIf] [-Confirm] [<CommonParameters>]
```

## DESCRIPTION
RTF saves keep going when something in the original file can't be kept and name it in a warning.

## EXAMPLES

### EXAMPLE 1
```powershell
$rtf = Open-OfficeRtf -Path .\Contract.rtf
$rtf.Paragraphs | ForEach-Object { $_.ToPlainText() }
Close-OfficeRtf -Document $rtf
```


### EXAMPLE 2
```powershell
Open-OfficeRtf -Path .\Notes.rtf {
    RtfParagraph 'Reviewed.' -Italic
}
```


### EXAMPLE 3
```powershell
$rtf = Open-OfficeRtf -LiteralPath .\upload.rtf -Untrusted
```


## PARAMETERS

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
Literal RTF files; accepts FileInfo.FullName and provider PSPath from the pipeline.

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
Load options, or a hashtable of their properties: resource limits, embedded objects and hyperlink policy.

```yaml
Type: RtfLoadOptions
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
RTF files, with FileSystem wildcard expansion.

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
Type: RtfSaveOptions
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
RTF text to read. The document has no file, so it opens without a content block.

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

### -Untrusted
Use the engine's untrusted limits, for files from outside. Use -LoadOptions instead to set the limits yourself.

```yaml
Type: SwitchParameter
Parameter Sets: Path, LiteralPath, Text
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

- `System.String`

## OUTPUTS

- `OfficeIMO.Rtf.RtfDocument`
- `System.IO.FileInfo`

## RELATED LINKS

- None
