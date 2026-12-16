---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Add-OfficeMarkdownHorizontalRule
## SYNOPSIS
Adds a Markdown horizontal rule.

## SYNTAX
### Context (Default)
```powershell
Add-OfficeMarkdownHorizontalRule [-PassThru] [<CommonParameters>]
```

### Document
```powershell
Add-OfficeMarkdownHorizontalRule -Document <MarkdownDocument> [-PassThru] [<CommonParameters>]
```

## DESCRIPTION
Adds a Markdown horizontal rule.

## EXAMPLES

### EXAMPLE 1
```powershell
PS> New-OfficeMarkdown -Path .\Report.md {
    Add-OfficeMarkdownHeading -Level 2 -Text 'Summary'
    Add-OfficeMarkdownParagraph -Text 'Key decisions and status.'
    Add-OfficeMarkdownHorizontalRule
    Add-OfficeMarkdownHeading -Level 2 -Text 'Appendix'
}
```

Appends a horizontal rule between sections of the current Markdown document.

### EXAMPLE 2
```powershell
PS> $servers = Import-OfficeCsv -Path .\Data\Servers.csv
New-OfficeMarkdown -Path .\Reports\Servers.md {
    MarkdownHeading 'Server inventory'
    foreach ($server in $servers) {
        MarkdownHeading $server.Name -Level 2
        MarkdownTable -InputObject $server -View Transpose
        MarkdownHorizontalRule
    }
}
```

Puts a rule between the sections for each server.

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

### CommonParameters
This cmdlet supports the common parameters: -Debug, -ErrorAction, -ErrorVariable, -InformationAction, -InformationVariable, -OutVariable, -OutBuffer, -PipelineVariable, -Verbose, -WarningAction, and -WarningVariable. For more information, see [about_CommonParameters](http://go.microsoft.com/fwlink/?LinkID=113216).

## INPUTS

- `OfficeIMO.Markdown.MarkdownDocument`

## OUTPUTS

- `OfficeIMO.Markdown.IMarkdownBlock`

## RELATED LINKS

- None
