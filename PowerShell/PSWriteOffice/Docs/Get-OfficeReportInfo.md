---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Get-OfficeReportInfo
## SYNOPSIS
Checks report definitions and returns compilation codes without running queries or reading saved rows.

## SYNTAX
### Path (Default)
```powershell
Get-OfficeReportInfo [-Path] <string[]> [-ThrottleLimit <int>] [<CommonParameters>]
```

### LiteralPath
```powershell
Get-OfficeReportInfo -LiteralPath <string[]> [-ThrottleLimit <int>] [<CommonParameters>]
```

## DESCRIPTION
Checks report definitions and returns compilation codes without running queries or reading saved rows.

## EXAMPLES

### EXAMPLE 1
```powershell
(Get-OfficeReportInfo -LiteralPath ./RegionalSales.rdlc).OutputCodes
```


### EXAMPLE 2
```powershell
Get-ChildItem ./Reports -Filter *.rpt | Get-OfficeReportInfo
```

Protected definitions return a blocked finding. Compilation does not qualify rendering.

## PARAMETERS

### -LiteralPath
Gets or sets input paths without wildcard expansion, binding FileInfo.FullName and provider PSPath.

```yaml
Type: String[]
Parameter Sets: LiteralPath
Aliases: PSPath, FullName
Possible values:

Required: True
Position: named
Default value: None
Accept pipeline input: True (ByPropertyName)
Accept wildcard characters: False
```

### -Path
Gets or sets input paths with provider wildcard expansion.

```yaml
Type: String[]
Parameter Sets: Path
Aliases: None
Possible values:

Required: True
Position: 0
Default value: None
Accept pipeline input: True (ByValue)
Accept wildcard characters: True
```

### -ThrottleLimit
Gets or sets the maximum number of concurrent background operations.

```yaml
Type: Int32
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

- `System.String[]`

## OUTPUTS

- `OfficeIMO.Workflows.OfficeReportInspection`

## RELATED LINKS

- None
