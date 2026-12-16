---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Add-OfficeMarkdownParagraph
## SYNOPSIS
Adds a Markdown paragraph.

## SYNTAX
### Text (Default)
```powershell
Add-OfficeMarkdownParagraph [-Text] <string> [-PassThru] [<CommonParameters>]
```

### DocumentText
```powershell
Add-OfficeMarkdownParagraph [-Text] <string> -Document <MarkdownDocument> [-PassThru] [<CommonParameters>]
```

### DocumentContent
```powershell
Add-OfficeMarkdownParagraph [-Content] <scriptblock> -Document <MarkdownDocument> [-PassThru] [<CommonParameters>]
```

### Content
```powershell
Add-OfficeMarkdownParagraph [-Content] <scriptblock> [-PassThru] [<CommonParameters>]
```

## DESCRIPTION
Adds a Markdown paragraph.

## EXAMPLES

### EXAMPLE 1
```powershell
PS> New-OfficeMarkdown -Path .\Report.md {
    Add-OfficeMarkdownHeading -Level 1 -Text 'Operational Report'
    Add-OfficeMarkdownParagraph -Text 'This report is generated automatically from validated source data.'
    Add-OfficeMarkdownParagraph -Text 'Use the linked artifacts for workbook, PDF, and presentation proof.'
}
```

Appends paragraph text to the current Markdown document.

### EXAMPLE 2
```powershell
PS> New-OfficeMarkdown -Path .\Reports\Backup-Status.md {
    MarkdownHeading 'Backup status'
    MarkdownParagraph {
        MarkdownText 'Overall: ' -Bold
        MarkdownText 'healthy. Details are on the '
        MarkdownText 'backup dashboard' -Link 'https://status.example.com/backups'
        MarkdownText '.'
    }
}
```

Builds the paragraph from MarkdownText runs so part of it is bold and part is a link.

## PARAMETERS

### -Content
Rich text composed with MarkdownText children.

```yaml
Type: ScriptBlock
Parameter Sets: DocumentContent, Content
Aliases: None
Possible values:

Required: True
Position: 0
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Document
Markdown document to update outside the DSL context.

```yaml
Type: MarkdownDocument
Parameter Sets: DocumentText, DocumentContent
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
Parameter Sets: Text, DocumentText, DocumentContent, Content
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Text
Paragraph text.

```yaml
Type: String
Parameter Sets: Text, DocumentText
Aliases: None
Possible values:

Required: True
Position: 0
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
