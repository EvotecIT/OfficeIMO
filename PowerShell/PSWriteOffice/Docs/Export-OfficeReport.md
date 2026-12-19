---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Export-OfficeReport
## SYNOPSIS
Exports Crystal Reports, RDL and RDLC files to PDF, Excel, Word, HTML, RTF, CSV, JSON or XML.

## SYNTAX
### Path (Default)
```powershell
Export-OfficeReport [-Path] <string[]> [-OutputPath <string>] [-OutputDirectory <string>] [-Format <string>] [-Data <Object>] [-DataPath <string>] [-Parameter <hashtable>] [-UseSavedData] [-FormatKey <byte[]>] [-DatasetName <string>] [-ExcelLayout <ReportExcelLayout>] [-HtmlLayout <ReportHtmlLayout>] [-FailOnLoss] [-NoClobber] [-Show] [-ReportVariable <string>] [-PassThru] [-ThrottleLimit <int>] [-WhatIf] [-Confirm] [<CommonParameters>]
```

### LiteralPath
```powershell
Export-OfficeReport -LiteralPath <string[]> [-OutputPath <string>] [-OutputDirectory <string>] [-Format <string>] [-Data <Object>] [-DataPath <string>] [-Parameter <hashtable>] [-UseSavedData] [-FormatKey <byte[]>] [-DatasetName <string>] [-ExcelLayout <ReportExcelLayout>] [-HtmlLayout <ReportHtmlLayout>] [-FailOnLoss] [-NoClobber] [-Show] [-ReportVariable <string>] [-PassThru] [-ThrottleLimit <int>] [-WhatIf] [-Confirm] [<CommonParameters>]
```

## DESCRIPTION
The report uses the rows you supply, or the rows saved in a Crystal report. No queries are run.
ReportVariable receives every difference from the report, or the export fails with FailOnLoss.

## EXAMPLES

### EXAMPLE 1
```powershell
$sales = [pscustomobject]@{ Region = 'North'; Amount = 10 }, [pscustomobject]@{ Region = 'South'; Amount = 7.5 }
Export-OfficeReport -Path ./RegionalSales.rdlc -OutputPath ./Sales.pdf -Data $sales
```

A report with several datasets takes a hashtable with one entry per dataset name.

### EXAMPLE 2
```powershell
Export-OfficeReport ./RegionalSales.rdlc -OutputPath ./Sales.xlsx -DataPath ./sales.json -Show
```


### EXAMPLE 3
```powershell
$key = [IO.File]::ReadAllBytes('./crystal-format.key')
Get-ChildItem ./Reports -Filter *.rpt | Export-OfficeReport -OutputDirectory ./Pdf -UseSavedData -FormatKey $key
```

Crystal Reports encrypts saved data with a key that belongs to the file format. The module does not include it.

## PARAMETERS

### -Data
Rows for the report: objects, a DataTable, a DataSet, or a hashtable of rows by dataset name.

```yaml
Type: Object
Parameter Sets: Path, LiteralPath
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -DataPath
JSON file with rows by dataset name, and optionally parameter values.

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

### -DatasetName
Dataset written to a CSV file. Required when the report has several.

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

### -ExcelLayout
Excel workbook content: rows as tables, or one worksheet per report page.

```yaml
Type: ReportExcelLayout
Parameter Sets: Path, LiteralPath
Aliases: None
Possible values: Data, Pages

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -FailOnLoss
Fail instead of listing differences from the report in -ReportVariable.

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

### -Format
File format written to OutputDirectory.

```yaml
Type: String
Parameter Sets: Path, LiteralPath
Aliases: None
Possible values: pdf, xlsx, docx, html, rtf, csv, json, xml

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -FormatKey
The 16-byte key that decrypts encrypted Crystal reports. The module does not include it.

```yaml
Type: Byte[]
Parameter Sets: Path, LiteralPath
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -HtmlLayout
HTML layout: the report pages, or content that adapts to the window.

```yaml
Type: ReportHtmlLayout
Parameter Sets: Path, LiteralPath
Aliases: None
Possible values: Pages, Responsive

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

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

### -NoClobber
Refuse to replace an existing file.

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

### -OutputDirectory
Destination folder for one or more reports. Each file keeps its report name.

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

### -OutputPath
Destination file for one report. The extension selects the format.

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

### -Parameter
Report parameter values by name.

```yaml
Type: Hashtable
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
Return each written file.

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

### -ReportVariable
Variable that receives the conversion report. Several exports give it one report each.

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

### -Show
Open each exported file in its default application.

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

### -UseSavedData
Use the rows saved in a Crystal report. Needs FormatKey.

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

### CommonParameters
This cmdlet supports the common parameters: -Debug, -ErrorAction, -ErrorVariable, -InformationAction, -InformationVariable, -OutVariable, -OutBuffer, -PipelineVariable, -Verbose, -WarningAction, and -WarningVariable. For more information, see [about_CommonParameters](http://go.microsoft.com/fwlink/?LinkID=113216).

## INPUTS

- `None`

## OUTPUTS

- `System.IO.FileInfo`

## RELATED LINKS

- None
