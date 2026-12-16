---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# New-OfficeWordOdtOptions
## SYNOPSIS
Creates Word to ODT conversion settings.

## SYNTAX
### Default (Default)
```powershell
New-OfficeWordOdtOptions [-FailOnLoss] [-NoImages] [-NoHeadersAndFooters] [<CommonParameters>]
```

## DESCRIPTION
Creates Word to ODT conversion settings.

## EXAMPLES

### EXAMPLE 1
```powershell
PS> $options = New-OfficeWordOdtOptions -NoImages -NoHeadersAndFooters
Convert-OfficeDocument -Path .\Report.docx -OutputPath .\Report.odt -Options $options
```


### EXAMPLE 2
```powershell
PS> $options = New-OfficeWordOdtOptions -FailOnLoss
Get-ChildItem -Path .\Reports\2025 -Filter *.docx |
    Convert-OfficeDocument -To OpenDocument -OutputDirectory .\Archive\2025 -Options $options
```

Converts a folder of reports to .odt and fails a file on any loss, so the records archive only holds faithful copies.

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

- `OfficeIMO.Word.OpenDocument.WordOdtExportOptions`

## RELATED LINKS

- None
