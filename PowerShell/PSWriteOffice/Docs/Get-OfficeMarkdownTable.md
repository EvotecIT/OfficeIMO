---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Get-OfficeMarkdownTable
## SYNOPSIS
Gets Markdown tables from a Markdown document.

## SYNTAX
### Document (Default)
```powershell
Get-OfficeMarkdownTable [-Document <MarkdownDocument>] [-As <OfficeMarkdownTableOutput>] [<CommonParameters>]
```

### Path
```powershell
Get-OfficeMarkdownTable [-Path] <string> [-LoadOptions <MarkdownLoadOptions>] [-As <OfficeMarkdownTableOutput>] [<CommonParameters>]
```

### LiteralPath
```powershell
Get-OfficeMarkdownTable -LiteralPath <string> [-LoadOptions <MarkdownLoadOptions>] [-As <OfficeMarkdownTableOutput>] [<CommonParameters>]
```

### Text
```powershell
Get-OfficeMarkdownTable -Text <string> [-LoadOptions <MarkdownLoadOptions>] [-As <OfficeMarkdownTableOutput>] [<CommonParameters>]
```

## DESCRIPTION
Gets Markdown tables from a Markdown document.

## EXAMPLES

### EXAMPLE 1
```powershell
Open-OfficeMarkdown -Path .\Report.md | Get-OfficeMarkdownTable -As Object
```

Returns table rows as PowerShell objects using the Markdown header row as property names.

### EXAMPLE 2
```powershell
Get-OfficeMarkdownTable -Path .\Docs\Inventory.md -As Object |
                Where-Object Environment -eq 'Production' |
                Export-OfficeExcel -Path .\Reports\Production-Servers.xlsx -Sheet Servers
```

Reads the server table maintained in Markdown and exports the production rows to Excel.

## PARAMETERS

### -As
Table returns each table block; Object returns each row as a PowerShell object named by the header row.

```yaml
Type: OfficeMarkdownTableOutput
Parameter Sets: Document, Path, LiteralPath, Text
Aliases: None
Possible values: Table, Object

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Document
Caller-owned document; omission uses the enclosing Markdown document.

```yaml
Type: MarkdownDocument
Parameter Sets: Document
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: True (ByValue)
Accept wildcard characters: False
```

### -LiteralPath
Literal input file, including a FileInfo pipeline.

```yaml
Type: String
Parameter Sets: LiteralPath
Aliases: FullName, PSPath
Possible values:

Required: True
Position: named
Default value: None
Accept pipeline input: True (ByPropertyName)
Accept wildcard characters: False
```

### -LoadOptions
Load options, or a hashtable of their properties.

```yaml
Type: MarkdownLoadOptions
Parameter Sets: Path, LiteralPath, Text
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Path
Input file with FileSystem wildcard expansion.

```yaml
Type: String
Parameter Sets: Path
Aliases: None
Possible values:

Required: True
Position: 0
Default value: None
Accept pipeline input: True (ByValue)
Accept wildcard characters: True
```

### -Text
Markdown source text.

```yaml
Type: String
Parameter Sets: Text
Aliases: None
Possible values:

Required: True
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### CommonParameters
This cmdlet supports the common parameters: -Debug, -ErrorAction, -ErrorVariable, -InformationAction, -InformationVariable, -OutVariable, -OutBuffer, -PipelineVariable, -Verbose, -WarningAction, and -WarningVariable. For more information, see [about_CommonParameters](http://go.microsoft.com/fwlink/?LinkID=113216).

## INPUTS

- `OfficeIMO.Markdown.MarkdownDocument`
- `System.String`

## OUTPUTS

- `OfficeIMO.Markdown.TableBlock`
- `System.Management.Automation.PSObject`

## RELATED LINKS

- None
