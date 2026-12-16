---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# New-OfficeExcelOdsOptions
## SYNOPSIS
Creates Excel to ODS conversion settings.

## SYNTAX
### Default (Default)
```powershell
New-OfficeExcelOdsOptions [-FailOnLoss] [-IncludeBasicStyles] [-MaxCells <Int64>] [-MaxRows <Int32>] [-MaxColumns <Int32>] [<CommonParameters>]
```

## DESCRIPTION
Creates Excel to ODS conversion settings.

## EXAMPLES

### EXAMPLE 1
```powershell
PS> $options = New-OfficeExcelOdsOptions -IncludeBasicStyles -MaxRows 10000 -MaxColumns 100
Convert-OfficeDocument -Path .\Data.xlsx -OutputPath .\Data.ods -Options $options
```


### EXAMPLE 2
```powershell
PS> $ods = New-OfficeExcelOdsOptions -IncludeBasicStyles -MaxRows 200000 -MaxColumns 200
Convert-OfficeDocument -Path .\Archive\*.xlsx -To Ods -OutputDirectory .\Archive\Ods -Options $ods
```

Converts the archive folder to OpenDocument with row and column limits that protect the run from oversized files.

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

### -IncludeBasicStyles
Copy common font, fill, and number-format styles.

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

### -MaxCells
Maximum cells materialized during conversion.

```yaml
Type: Int64
Parameter Sets: Default
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -MaxColumns
Maximum spreadsheet columns.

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

### -MaxRows
Maximum spreadsheet rows.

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

- `OfficeIMO.Excel.OpenDocument.ExcelOdsExportOptions`

## RELATED LINKS

- None
