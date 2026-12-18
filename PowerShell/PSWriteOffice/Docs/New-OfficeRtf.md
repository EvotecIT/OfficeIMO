---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# New-OfficeRtf
## SYNOPSIS
Creates an RTF document, live or from a content block that is saved when the block completes.

## SYNTAX
### Live (Default)
```powershell
New-OfficeRtf [[-Path] <string>] [-Force] [-WhatIf] [-Confirm] [<CommonParameters>]
```

### Content
```powershell
New-OfficeRtf [-Path] <string> [-Content] <scriptblock> [-Force] [-SaveOptions <RtfSaveOptions>] [-PassThru] [-AllowLoss] [-Show] [-WhatIf] [-Confirm] [<CommonParameters>]
```

## DESCRIPTION
Creates an RTF document, optionally with paragraphs from -Text or the pipeline.

## EXAMPLES

### EXAMPLE 1
```powershell
New-OfficeRtf -Path .\Note.rtf {
    RtfParagraph 'Server maintenance starts at 22:00.'
    RtfParagraph 'Expect a short outage.'
}
```


### EXAMPLE 2
```powershell
New-OfficeRtf -Path .\Notes\Change-Notice.rtf -Content {
    RtfParagraph 'Change notice' -Bold -Alignment Center
    RtfParagraph 'The file servers restart on Saturday at 22:00.'
    RtfParagraph 'Save your work before you leave.' -Italic
}
```

A content block of RtfParagraph commands, saved when the block ends.

### EXAMPLE 3
```powershell
$document = New-OfficeRtf -Path .\Draft.rtf
Add-OfficeRtfParagraph -Document $document -Text 'Draft'
Save-OfficeRtf -Document $document
```


## PARAMETERS

### -AllowLoss
Explicitly accept reductions reported by the content block's native save.

```yaml
Type: SwitchParameter
Parameter Sets: Content
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Content
Authoring block to complete before the document is atomically saved and closed.

```yaml
Type: ScriptBlock
Parameter Sets: Content
Aliases: None
Possible values:

Required: True
Position: 1
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Force
Replace an existing file. A failed block leaves it unchanged.

```yaml
Type: SwitchParameter
Parameter Sets: Live, Content
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -PassThru
Return the saved FileInfo after a completed content block.

```yaml
Type: SwitchParameter
Parameter Sets: Content
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Path
Optional associated destination for a live document; required when a content block saves a file.

```yaml
Type: String
Parameter Sets: Live, Content
Aliases: FilePath
Possible values:

Required: False
Position: 0
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -SaveOptions
Save options for the content block, or a hashtable of their properties. -AllowLoss overrides their loss policy.

```yaml
Type: RtfSaveOptions
Parameter Sets: Content
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Show
Open the saved result in its registered application after the content block succeeds.

```yaml
Type: SwitchParameter
Parameter Sets: Content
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

- `System.String[]`

## OUTPUTS

- `OfficeIMO.Rtf.RtfDocument`
- `System.IO.FileInfo`

## RELATED LINKS

- None
