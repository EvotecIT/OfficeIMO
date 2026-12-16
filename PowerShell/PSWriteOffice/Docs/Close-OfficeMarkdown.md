---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Close-OfficeMarkdown
## SYNOPSIS
Completes a live Markdown document's lifetime without saving.

## SYNTAX
### Document (Default)
```powershell
Close-OfficeMarkdown -Document <MarkdownDocument> [<CommonParameters>]
```

## DESCRIPTION
Completes a live Markdown document's lifetime without saving.

## EXAMPLES

### EXAMPLE 1
```powershell
$document | Close-OfficeMarkdown
```


### EXAMPLE 2
```powershell
PS> $doc = Open-OfficeMarkdown -Path .\Docs\Runbook.md
Get-OfficeMarkdownHeading -Document $doc -MaxLevel 2 | Select-Object Level, Text
Close-OfficeMarkdown -Document $doc
```

Opens a runbook, lists its top-level sections and closes it without writing changes.

## PARAMETERS

### -Document
Markdown document to close.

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

### CommonParameters
This cmdlet supports the common parameters: -Debug, -ErrorAction, -ErrorVariable, -InformationAction, -InformationVariable, -OutVariable, -OutBuffer, -PipelineVariable, -Verbose, -WarningAction, and -WarningVariable. For more information, see [about_CommonParameters](http://go.microsoft.com/fwlink/?LinkID=113216).

## INPUTS

- `OfficeIMO.Markdown.MarkdownDocument`

## OUTPUTS

- `System.Void`

## RELATED LINKS

- None
