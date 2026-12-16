---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Open-OfficeEmail
## SYNOPSIS
Reads an EML, EMLX, MSG, OFT or TNEF message, or edits it in a content block that saves it back.

## SYNTAX
### Path (Default)
```powershell
Open-OfficeEmail [-Path] <string> [[-Content] <scriptblock>] [-PassThru] [-AllowLoss] [-LoadOptions <EmailLoadOptions>] [-ReportVariable <string>] [-WhatIf] [-Confirm] [<CommonParameters>]
```

### LiteralPath
```powershell
Open-OfficeEmail [[-Content] <scriptblock>] -LiteralPath <string> [-PassThru] [-AllowLoss] [-LoadOptions <EmailLoadOptions>] [-ReportVariable <string>] [-WhatIf] [-Confirm] [<CommonParameters>]
```

## DESCRIPTION
Reads a native EML, EMLX, MSG, or TNEF artifact with bounded diagnostics.

## EXAMPLES

### EXAMPLE 1
```powershell
PS> $message = Open-OfficeEmail -Path .\Message.msg -LoadOptions @{ IncludeAttachmentContent = $false; MaxAttachmentBytes = 25MB } -ReportVariable report
$report.Diagnostics
```


### EXAMPLE 2
```powershell
PS> Open-OfficeEmail -Path .\Notice.eml { $_.Subject = 'Maintenance moved to Saturday' }
```


## PARAMETERS

### -AllowLoss
Accept reductions reported when the block's changes are saved.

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
Block that edits the message, available as $_. The file is saved when the block completes; without a block the message is returned.

```yaml
Type: ScriptBlock
Parameter Sets: Path, LiteralPath
Aliases: None
Possible values:

Required: False
Position: 1
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -LiteralPath
Exact input path without wildcard expansion.

```yaml
Type: String
Parameter Sets: LiteralPath
Aliases: PSPath, FullName
Possible values:

Required: True
Position: named
Default value: None
Accept pipeline input: True (ByPropertyName)
Accept wildcard characters: False
```

### -LoadOptions
Format detection, compound-file, MIME, attachment and size limits, or a hashtable of their properties.

```yaml
Type: EmailLoadOptions
Parameter Sets: Path, LiteralPath
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -PassThru
Return the saved FileInfo after the block completes.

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
Path to an EML, EMLX, MSG, OFT, TNEF, or winmail.dat file.

```yaml
Type: String
Parameter Sets: Path
Aliases: None
Possible values:

Required: True
Position: 0
Default value: None
Accept pipeline input: True (ByValue)
Accept wildcard characters: False
```

### -ReportVariable
Name of a variable that receives the read report with its diagnostics, without the dollar sign. Several messages store an array in pipeline order.

```yaml
Type: String
Parameter Sets: Path, LiteralPath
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

- `OfficeIMO.Email.EmailDocument`
- `System.IO.FileInfo`

## RELATED LINKS

- None
