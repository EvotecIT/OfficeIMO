---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Add-OfficeMarkdownCode
## SYNOPSIS
Adds a Markdown code block.

## SYNTAX
### Context (Default)
```powershell
Add-OfficeMarkdownCode [[-Language] <string>] [-Text] <string> [-PassThru] [<CommonParameters>]
```

### Document
```powershell
Add-OfficeMarkdownCode [[-Language] <string>] [-Text] <string> -Document <MarkdownDocument> [-PassThru] [<CommonParameters>]
```

## DESCRIPTION
Adds a Markdown code block.

## EXAMPLES

### EXAMPLE 1
```powershell
PS> $script = @(
    'Import-Module PSWriteOffice'
    'Get-OfficeExcelSummary -Path .\report.xlsx'
) -join [Environment]::NewLine
New-OfficeMarkdown -Path .\Cookbook.md {
    Add-OfficeMarkdownHeading -Level 2 -Text 'Workbook summary'
    Add-OfficeMarkdownCode -Language 'powershell' -Text $script
}
```

Appends a fenced code block with a language identifier.

### EXAMPLE 2
```powershell
PS> New-OfficeMarkdown -Path .\Docs\Log-Cleanup.md {
    MarkdownHeading 'Log cleanup task'
    MarkdownParagraph 'The scheduled task runs this script every night at 02:00.'
    MarkdownCode -Language powershell -Text (Get-Content -Path .\Scripts\Remove-OldLogs.ps1 -Raw)
    MarkdownHeading 'Configuration' -Level 2
    MarkdownCode -Language json -Text (Get-Content -Path .\Scripts\cleanup.json -Raw)
}
```

Embeds the script and its configuration file in a runbook page.

## PARAMETERS

### -Document
Markdown document to update outside the DSL context.

```yaml
Type: MarkdownDocument
Parameter Sets: Document
Aliases: None
Possible values:

Required: True
Position: named
Default value: None
Accept pipeline input: True (ByValue)
Accept wildcard characters: False
```

### -Language
Code language identifier.

```yaml
Type: String
Parameter Sets: Context, Document
Aliases: None
Possible values:

Required: False
Position: 0
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -PassThru
Return the block this command added.

```yaml
Type: SwitchParameter
Parameter Sets: Context, Document
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Text
Code content.

```yaml
Type: String
Parameter Sets: Context, Document
Aliases: None
Possible values:

Required: True
Position: 1
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### CommonParameters
This cmdlet supports the common parameters: -Debug, -ErrorAction, -ErrorVariable, -InformationAction, -InformationVariable, -OutVariable, -OutBuffer, -PipelineVariable, -Verbose, -WarningAction, and -WarningVariable. For more information, see [about_CommonParameters](http://go.microsoft.com/fwlink/?LinkID=113216).

## INPUTS

- `OfficeIMO.Markdown.MarkdownDocument`

## OUTPUTS

- `OfficeIMO.Markdown.IMarkdownBlock`

## RELATED LINKS

- None
