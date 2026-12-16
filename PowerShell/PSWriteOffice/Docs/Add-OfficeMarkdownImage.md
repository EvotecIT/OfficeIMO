---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Add-OfficeMarkdownImage
## SYNOPSIS
Adds a Markdown image.

## SYNTAX
### Context (Default)
```powershell
Add-OfficeMarkdownImage [-Path] <string> [-AltText <string>] [-Title <string>] [-Width <OfficeLength>] [-Height <OfficeLength>] [-PassThru] [<CommonParameters>]
```

### Document
```powershell
Add-OfficeMarkdownImage [-Path] <string> -Document <MarkdownDocument> [-AltText <string>] [-Title <string>] [-Width <OfficeLength>] [-Height <OfficeLength>] [-PassThru] [<CommonParameters>]
```

## DESCRIPTION
Adds a Markdown image.

## EXAMPLES

### EXAMPLE 1
```powershell
PS> New-OfficeMarkdown -Path .\Report.md {
    Add-OfficeMarkdownHeading -Level 2 -Text 'Architecture'
    Add-OfficeMarkdownImage -Path '.\Assets\architecture.png' -AltText 'Architecture diagram' -Title 'Current architecture' -Width 640px
}
```

Appends an image block with accessibility text and optional presentation metadata.

### EXAMPLE 2
```powershell
PS> Export-OfficeDocumentImage -Path .\Reports\Q3-Sales.xlsx -Sheet Summary -Chart Revenue -OutputPath .\Reports\revenue.png
            New-OfficeMarkdown -Path .\Reports\Q3-Sales.md {
                MarkdownHeading 'Q3 sales'
                MarkdownImage .\revenue.png -Alt 'Revenue by region' -Title 'Q3 revenue' -Width 600px
            }
```

Renders the revenue chart from the Q3 workbook to PNG and references it in the report at 600 pixels wide.

## PARAMETERS

### -AltText
Alternative text for the image.

```yaml
Type: String
Parameter Sets: Context, Document
Aliases: None
Possible values:

Required: False
Position: named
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

### -Height
Optional image height; numbers mean points and unit suffixes are accepted.

```yaml
Type: OfficeLength
Parameter Sets: Context, Document
Aliases: None
Possible values:

Required: False
Position: named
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

### -Path
Image path or URL.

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

### -Title
Optional title for the image.

```yaml
Type: String
Parameter Sets: Context, Document
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Width
Optional image width; numbers mean points and unit suffixes are accepted.

```yaml
Type: OfficeLength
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
