---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Add-OfficeMarkdownDefinitionList
## SYNOPSIS
Adds a Markdown definition list.

## SYNTAX
### Context (Default)
```powershell
Add-OfficeMarkdownDefinitionList [-Definition] <IDictionary> [-PassThru] [<CommonParameters>]
```

### Document
```powershell
Add-OfficeMarkdownDefinitionList [-Definition] <IDictionary> -Document <MarkdownDocument> [-PassThru] [<CommonParameters>]
```

## DESCRIPTION
Adds a Markdown definition list.

## EXAMPLES

### EXAMPLE 1
```powershell
PS> MarkdownDefinitionList -Definition @{ SLA = 'Service level agreement'; SLO = 'Service level objective' }
```

Appends a definition list built from the provided pairs.

### EXAMPLE 2
```powershell
PS> $terms = [ordered]@{
    SLA = 'Service level agreement: the availability we commit to customers.'
    SLO = 'Service level objective: the internal target that protects the SLA.'
    MTTR = 'Mean time to restore: the average time from incident start to recovery.'
}
New-OfficeMarkdown -Path .\Docs\Glossary.md {
    MarkdownHeading 'Glossary'
    MarkdownDefinitionList -Definition $terms
}
```

An ordered dictionary keeps the terms in the order they are written.

## PARAMETERS

### -Definition
Dictionary of term/definition pairs to render.

```yaml
Type: IDictionary
Parameter Sets: Context, Document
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
