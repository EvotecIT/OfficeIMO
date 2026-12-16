---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Get-OfficeExcelNumberFormatPreset
## SYNOPSIS
Lists OfficeIMO Excel number format presets and their format codes.

## SYNTAX
### Default (Default)
```powershell
Get-OfficeExcelNumberFormatPreset [-Decimals <int>] [-Culture <cultureinfo>] [<CommonParameters>]
```

## DESCRIPTION
Lists OfficeIMO Excel number format presets and their format codes.

## EXAMPLES

### EXAMPLE 1
```powershell
Get-OfficeExcelNumberFormatPreset
```

Shows the preset names usable with -ColumnFormat and -Style and the format codes they produce.

### EXAMPLE 2
```powershell
Get-OfficeExcelNumberFormatPreset -Decimals 1 -Culture de-DE
```

Shows the presets with one decimal place as they are written for German workbooks.

## PARAMETERS

### -Culture
Culture name used for currency symbols, such as en-US or pl-PL.

```yaml
Type: CultureInfo
Parameter Sets: Default
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Decimals
Decimal places used for decimal, percent, currency, and scientific presets.

```yaml
Type: Int32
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

- `System.Management.Automation.PSObject`

## RELATED LINKS

- None
