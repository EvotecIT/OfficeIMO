---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# New-OfficeExcelOpenDocumentOptions
## SYNOPSIS
Creates Excel/OpenDocument conversion settings.

## SYNTAX
### Default (Default)
```powershell
New-OfficeExcelOpenDocumentOptions [-LossPolicy <OfficeLossPolicy>] [-IncludeBasicStyles] [-MaxCells <Int64>] [-MaxRows <Int32>] [-MaxColumns <Int32>] [<CommonParameters>]
```

## DESCRIPTION
Creates Excel/OpenDocument conversion settings.

## EXAMPLES

### EXAMPLE 1
```powershell
PS> $options = New-OfficeExcelOpenDocumentOptions -IncludeBasicStyles -MaxRows 10000 -MaxColumns 100
ConvertTo-OfficeOpenDocument -Path .\Data.xlsx -OutputPath .\Data.ods -ExcelOptions $options
```


## PARAMETERS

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

### -LossPolicy
Whether conversion loss is reported or rejected.

```yaml
Type: OfficeLossPolicy
Parameter Sets: Default
Aliases: None
Possible values: Report, Fail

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

- `OfficeIMO.Excel.OpenDocument.ExcelOpenDocumentConversionOptions`

## RELATED LINKS

- None
