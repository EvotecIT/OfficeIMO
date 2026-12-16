---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Add-OfficeMarkdownQuote
## SYNOPSIS
Adds a Markdown block quote.

## SYNTAX
### Context (Default)
```powershell
Add-OfficeMarkdownQuote [-Text] <string> [-PassThru] [<CommonParameters>]
```

### Document
```powershell
Add-OfficeMarkdownQuote [-Text] <string> -Document <MarkdownDocument> [-PassThru] [<CommonParameters>]
```

## DESCRIPTION
Adds a Markdown block quote.

## EXAMPLES

### EXAMPLE 1
```powershell
PS> New-OfficeMarkdown -Path .\ExecutiveSummary.md {
    Add-OfficeMarkdownHeading -Level 1 -Text 'Executive summary'
    Add-OfficeMarkdownQuote -Text 'The release is ready when examples, generated docs, and artifact readback all agree.'
    Add-OfficeMarkdownParagraph -Text 'Detailed validation follows.'
}
```

Appends a quote block to the current Markdown document.

### EXAMPLE 2
```powershell
PS> $comments = Import-OfficeCsv -Path .\Data\Survey.csv | Where-Object { [int]$_.Score -ge 9 } | Select-Object -First 3
New-OfficeMarkdown -Path .\Reports\Customer-Voice.md {
    MarkdownHeading 'What customers said'
    foreach ($comment in $comments) {
        MarkdownQuote "$($comment.Comment) ($($comment.Company))"
    }
}
```

Adds the top three comments from a customer survey as quotes.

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

### -Text
Quote text.

```yaml
Type: String
Parameter Sets: Context, Document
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
