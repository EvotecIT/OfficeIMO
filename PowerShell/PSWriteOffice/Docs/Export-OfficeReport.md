---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Export-OfficeReport
## SYNOPSIS
Renders a local RDL or RDLC with JSON bindings to a new PDF or paginated XLSX file.

## SYNTAX
### LiteralPath (Default)
```powershell
Export-OfficeReport [-LiteralPath] <string> [-DataPath] <string> [-OutputPath] <string> [-WhatIf] [-Confirm] [<CommonParameters>]
```

## DESCRIPTION
Renders a local RDL or RDLC with JSON bindings to a new PDF or paginated XLSX file.

## EXAMPLES

### EXAMPLE 1
```powershell
Export-OfficeReport -LiteralPath ./RegionalSales.rdlc -DataPath ./sales.json -OutputPath ./sales.pdf
```

The JSON file contains a datasets object with one array per named dataset. No queries are run.

### EXAMPLE 2
```powershell
Export-OfficeReport ./RegionalSales.rdlc ./sales.json ./sales.xlsx -WhatIf
```


## PARAMETERS

### -DataPath
JSON file with named datasets.

```yaml
Type: String
Parameter Sets: LiteralPath
Aliases: None
Possible values:

Required: True
Position: 1
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -LiteralPath
Local report definition without wildcard expansion.

```yaml
Type: String
Parameter Sets: LiteralPath
Aliases: None
Possible values:

Required: True
Position: 0
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -OutputPath
New PDF or XLSX file. An existing file is never replaced.

```yaml
Type: String
Parameter Sets: LiteralPath
Aliases: None
Possible values:

Required: True
Position: 2
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### CommonParameters
This cmdlet supports the common parameters: -Debug, -ErrorAction, -ErrorVariable, -InformationAction, -InformationVariable, -OutVariable, -OutBuffer, -PipelineVariable, -Verbose, -WarningAction, and -WarningVariable. For more information, see [about_CommonParameters](http://go.microsoft.com/fwlink/?LinkID=113216).

## INPUTS

- `None`

## OUTPUTS

- `OfficeIMO.Workflows.OfficeReportExportResult`

## RELATED LINKS

- None
