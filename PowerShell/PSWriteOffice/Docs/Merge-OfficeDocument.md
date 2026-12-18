---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Merge-OfficeDocument
## SYNOPSIS
Combines documents of the same native format in input order.

## SYNTAX
### Path (Default)
```powershell
Merge-OfficeDocument [-Path] <string[]> -OutputPath <string> [-Password <securestring[]>] [-Options <Object[]>] [-NoClobber] [-PassThru] [-ReportVariable <string>] [-Show] [-WhatIf] [-Confirm] [<CommonParameters>]
```

### Document
```powershell
Merge-OfficeDocument [-Path] <string[]> -Document <IDisposable> [-OutputPath <string>] [-Password <securestring[]>] [-Options <Object[]>] [-NoClobber] [-PassThru] [-ReportVariable <string>] [-WhatIf] [-Confirm] [<CommonParameters>]
```

### LiteralPath
```powershell
Merge-OfficeDocument -LiteralPath <string[]> -OutputPath <string> [-Password <securestring[]>] [-Options <Object[]>] [-NoClobber] [-PassThru] [-ReportVariable <string>] [-Show] [-WhatIf] [-Confirm] [<CommonParameters>]
```

## DESCRIPTION
Supports PDF, Open XML Word and Excel, YAML and TOML files. Binary projection and conversion are not performed.
Word, Excel, YAML and TOML live documents can receive appended files and remain caller-owned. PDF merging creates a
new document, so live PDF targets are not supported. PassThru returns a saved FileInfo for file input or the live
document for Document input. ReportVariable stores the native report for PDF file merges and one report per
overlay for YAML and TOML merges. Native merge options determine which content is imported.

YAML inputs (.yaml and .yml mix freely) are overlaid in order onto the first file or the live document, the way
Helm combines values files: mappings merge key by key, sequences follow the Lists option ('Replace', 'Append',
or @{ MergeByKey = 'name' }), and only the lines the merge changes differ from the base file.

TOML inputs are overlaid the same way, as layered pyproject.toml, Cargo.toml or tool settings combine: tables
merge key by key whatever their syntax, arrays and arrays of tables follow the Lists option in the same three forms
(@{ MergeByKey = 'name' } matches [[package]] tables by name), and the base keeps its comments and layout. A value
that changes kind, such as a table over a string, takes the overlay's value and is reported in the merge report.

## EXAMPLES

### EXAMPLE 1
```powershell
Merge-OfficeDocument -Path ./agenda.pdf, ./minutes.pdf -OutputPath ./board-pack.pdf -PassThru
```


### EXAMPLE 2
```powershell
Get-ChildItem ./weekly -Filter *.docx | Sort-Object Name | Merge-OfficeDocument -OutputPath ./monthly.docx
```


### EXAMPLE 3
```powershell
Merge-OfficeDocument -Path ./values.yaml, ./values.prod.yaml -OutputPath ./values.merged.yaml -Options @{ NullRemovesKey = $true } -ReportVariable merge
            $merge
```


### EXAMPLE 4
```powershell
Merge-OfficeDocument -Path ./pyproject.toml, ./pyproject.local.toml -OutputPath ./pyproject.merged.toml -ReportVariable merge
```


### EXAMPLE 5
```powershell
Merge-OfficeDocument -Path ./plugins.toml, ./plugins.local.toml -OutputPath ./plugins.merged.toml -Options @{ Lists = @{ MergeByKey = 'name' } }
```


### EXAMPLE 6
```powershell
Merge-OfficeDocument -Document $proposal -Path ./scope.docx, ./pricing.docx -OutputPath ./proposal.docx
```


## PARAMETERS

### -Document
A single editable Word, Excel, YAML or TOML document to append to; ownership stays with the caller.

```yaml
Type: IDisposable
Parameter Sets: Document
Aliases: None
Possible values:

Required: True
Position: named
Default value: None
Accept pipeline input: True (ByValue)
Accept wildcard characters: False
```

### -LiteralPath
Literal files in merge order, including FileInfo.FullName and provider PSPath properties.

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
Refuse to replace an existing destination; requires OutputPath.

```yaml
Type: SwitchParameter
Parameter Sets: Path, Document, LiteralPath
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Options
Native merge settings, Excel merge selections, and optional PDF read policy; property hashtables override merge settings.

```yaml
Type: Object[]
Parameter Sets: Path, Document, LiteralPath
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -OutputPath
Destination with the same extension as every input; optional for a live document.

```yaml
Type: String
Parameter Sets: Path, Document, LiteralPath
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -PassThru
Emit the saved FileInfo, or the caller-owned live document for Document input.

```yaml
Type: SwitchParameter
Parameter Sets: Path, Document, LiteralPath
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Password
One source password reused for all files, or one password per resolved file in order; use $null for an unencrypted file in a per-file list.

```yaml
Type: SecureString[]
Parameter Sets: Path, Document, LiteralPath
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Path
Files in merge order, or files appended to Document; wildcard matches retain provider order.

```yaml
Type: String[]
Parameter Sets: Path, Document
Aliases: None
Possible values:

Required: True
Position: 0
Default value: None
Accept pipeline input: True (ByValue)
Accept wildcard characters: True
```

### -ReportVariable
Name of a variable, without the dollar sign, that receives the native PDF merge report, or the YAML or TOML merge reports in overlay order, after a successful merge.

```yaml
Type: String
Parameter Sets: Path, Document, LiteralPath
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Show
Open the saved result through the shell after successful publication.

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

- `System.String[]`
- `System.IDisposable`

## OUTPUTS

- `System.IO.FileInfo`
- `OfficeIMO.Word.WordDocument`
- `OfficeIMO.Excel.ExcelDocument`
- `OfficeIMO.Pdf.PdfMergeReport`
- `OfficeIMO.OfficeEditReport`

## RELATED LINKS

- None
