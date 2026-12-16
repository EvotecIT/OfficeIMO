---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# New-OfficeOdtWordOptions
## SYNOPSIS
Creates ODT to Word conversion settings.

## SYNTAX
### Default (Default)
```powershell
New-OfficeOdtWordOptions [-FailOnLoss] [-NoImages] [-NoHeadersAndFooters] [<CommonParameters>]
```

## DESCRIPTION
Creates ODT to Word conversion settings.

## EXAMPLES

### EXAMPLE 1
```powershell
PS> $options = New-OfficeOdtWordOptions -NoImages -NoHeadersAndFooters
Convert-OfficeDocument -Path .\Report.odt -OutputPath .\Report.docx -Options $options
```


### EXAMPLE 2
```powershell
PS> $options = New-OfficeOdtWordOptions -FailOnLoss
Get-ChildItem -Path .\Archive\2025 -Filter *.odt |
    Convert-OfficeDocument -To Docx -OutputDirectory .\Reports\2025 -Options $options
```

Converts a folder of .odt files to Word and fails a file on any loss.

## PARAMETERS

### -FailOnLoss
Fail the conversion when the target cannot carry all of the source. Without it the loss is reported.

```yaml
Type: SwitchParameter
Parameter Sets: Default
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -NoHeadersAndFooters
Omit default headers and footers.

```yaml
Type: SwitchParameter
Parameter Sets: Default
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -NoImages
Omit embedded images.

```yaml
Type: SwitchParameter
Parameter Sets: Default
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

- `None`

## OUTPUTS

- `OfficeIMO.Word.OpenDocument.OdtWordExportOptions`

## RELATED LINKS

- None
