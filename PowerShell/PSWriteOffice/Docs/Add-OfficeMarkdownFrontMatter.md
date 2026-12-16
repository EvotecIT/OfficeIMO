---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Add-OfficeMarkdownFrontMatter
## SYNOPSIS
Adds YAML front matter to a Markdown document.

## SYNTAX
### Context (Default)
```powershell
Add-OfficeMarkdownFrontMatter [-InputObject] <Object> [-PassThru] [<CommonParameters>]
```

### Document
```powershell
Add-OfficeMarkdownFrontMatter [-InputObject] <Object> -Document <MarkdownDocument> [-PassThru] [<CommonParameters>]
```

## DESCRIPTION
Adds YAML front matter to a Markdown document.

## EXAMPLES

### EXAMPLE 1
```powershell
PS> MarkdownFrontMatter -InputObject @{ title = 'Weekly Report'; tags = @('ops','summary') }
```

Sets the document header using the supplied key/value pairs.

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

### -InputObject
Front matter data expressed as a hashtable or object.

```yaml
Type: Object
Parameter Sets: Context, Document
Aliases: None
Possible values:

Required: True
Position: 0
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -PassThru
Return the front matter block this command set.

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

- `OfficeIMO.Markdown.FrontMatterBlock`

## RELATED LINKS

- None
