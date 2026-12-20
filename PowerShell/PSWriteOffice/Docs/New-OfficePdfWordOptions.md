---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# New-OfficePdfWordOptions
## SYNOPSIS
Creates discoverable PDF-to-Word reconstruction settings.

## SYNTAX
### Default (Default)
```powershell
New-OfficePdfWordOptions [-TablesOnly] [-IncludeMetadata] [-PreservePageBreaks] [-IncludeEmptyPages] [-NoHeadings] [-NoParagraphs] [-ReadingOrder <PdfWordReadingOrder>] [-NoLists] [-NoTables] [-NoHeadersAndFooters] [-NoUriLinks] [-NoInternalLinks] [-BookmarkPrefix <string>] [-AllowedHyperlinkUriScheme <string[]>] [-ImageImport <PdfWordImageImport>] [-ImagePlacement <PdfWordImagePlacement>] [-IncludeFormFieldPlaceholders] [-MaxTableRows <Int32>] [-TableStyle <WordTableStyle>] [-RepeatHeaderRows] [-FitTablesToPageWidth] [-AlignNumericColumns] [-EmptyDocumentMessage <string>] [<CommonParameters>]
```

## DESCRIPTION
Creates discoverable PDF-to-Word reconstruction settings.

## EXAMPLES

### EXAMPLE 1
```powershell
$options = New-OfficePdfWordOptions -ImageImport None
Convert-OfficeDocument -Path ./Source.pdf -To Word -OutputPath ./Rebuilt.docx -Options $options
```


### EXAMPLE 2
```powershell
$options = New-OfficePdfWordOptions -TablesOnly
Convert-OfficeDocument -Path ./Tables.pdf -To Word -OutputPath ./Tables.docx -Options $options
```


## PARAMETERS

### -AlignNumericColumns
Right-align inferred numeric columns.

```yaml
Type: SwitchParameter
Parameter Sets: Default
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -AllowedHyperlinkUriScheme
Allowed absolute hyperlink URI schemes.

```yaml
Type: String[]
Parameter Sets: Default
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -BookmarkPrefix
Prefix for generated Word bookmarks.

```yaml
Type: String
Parameter Sets: Default
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -EmptyDocumentMessage
Text used when no supported content is detected.

```yaml
Type: String
Parameter Sets: Default
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -FitTablesToPageWidth
Fit imported tables to page width.

```yaml
Type: SwitchParameter
Parameter Sets: Default
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -ImageImport
How images reach Word: Embedded (default), EmbeddedWithPlaceholders for images that cannot be embedded, Placeholders instead of pixels, or None.

```yaml
Type: PdfWordImageImport
Parameter Sets: Default
Aliases: None
Possible values: Embedded, EmbeddedWithPlaceholders, Placeholders, None

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -ImagePlacement
Where embedded images sit: Inline at the PDF placement size (default), InlineIntrinsicSize, Positioned or PositionedIntrinsicSize.

```yaml
Type: PdfWordImagePlacement
Parameter Sets: Default
Aliases: None
Possible values: Inline, InlineIntrinsicSize, Positioned, PositionedIntrinsicSize

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -IncludeEmptyPages
Represent empty PDF pages.

```yaml
Type: SwitchParameter
Parameter Sets: Default
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -IncludeFormFieldPlaceholders
Represent AcroForm widgets with editable placeholders.

```yaml
Type: SwitchParameter
Parameter Sets: Default
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -IncludeMetadata
Copy PDF metadata into Word properties.

```yaml
Type: SwitchParameter
Parameter Sets: Default
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -MaxTableRows
Maximum body rows imported per table; omit to import all rows.

```yaml
Type: Int32
Parameter Sets: Default
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -NoHeadersAndFooters
Do not create Word headers and footers. Text repeated at the page edges stays in the document body; header and footer text marked as a PDF artifact is left out and reported, unless the read options include artifact text.

```yaml
Type: SwitchParameter
Parameter Sets: Default
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -NoHeadings
Exclude detected headings.

```yaml
Type: SwitchParameter
Parameter Sets: Default
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -NoInternalLinks
Exclude supported internal links.

```yaml
Type: SwitchParameter
Parameter Sets: Default
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -NoLists
Exclude detected lists.

```yaml
Type: SwitchParameter
Parameter Sets: Default
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -NoParagraphs
Exclude detected paragraphs.

```yaml
Type: SwitchParameter
Parameter Sets: Default
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -NoTables
Exclude detected tables.

```yaml
Type: SwitchParameter
Parameter Sets: Default
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -NoUriLinks
Exclude safe URI links.

```yaml
Type: SwitchParameter
Parameter Sets: Default
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -PreservePageBreaks
Represent source pages with Word page breaks.

```yaml
Type: SwitchParameter
Parameter Sets: Default
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -ReadingOrder
Order of reconstructed content: Logical (default) accounts for crop boxes, rotation and columns; TopToBottom keeps the earlier page sort.

```yaml
Type: PdfWordReadingOrder
Parameter Sets: Default
Aliases: None
Possible values: Logical, TopToBottom

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -RepeatHeaderRows
Repeat inferred table header rows.

```yaml
Type: SwitchParameter
Parameter Sets: Default
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -TablesOnly
Use the built-in tables-only import profile.

```yaml
Type: SwitchParameter
Parameter Sets: Default
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -TableStyle
Word table style for imported tables.

```yaml
Type: WordTableStyle
Parameter Sets: Default
Aliases: None
Possible values: TableNormal, TableGrid, PlainTable1, PlainTable2, PlainTable3, PlainTable4, PlainTable5, GridTable1Light, GridTable1LightAccent1, GridTable1LightAccent2, GridTable1LightAccent3, GridTable1LightAccent4, GridTable1LightAccent5, GridTable1LightAccent6, GridTable2, GridTable2Accent1, GridTable2Accent2, GridTable2Accent3, GridTable2Accent4, GridTable2Accent5, GridTable2Accent6, GridTable3, GridTable3Accent1, GridTable3Accent2, GridTable3Accent3, GridTable3Accent4, GridTable3Accent5, GridTable3Accent6, GridTable4, GridTable4Accent1, GridTable4Accent2, GridTable4Accent3, GridTable4Accent4, GridTable4Accent5, GridTable4Accent6, GridTable5Dark, GridTable5DarkAccent1, GridTable5DarkAccent2, GridTable5DarkAccent3, GridTable5DarkAccent4, GridTable5DarkAccent5, GridTable5DarkAccent6, GridTable6Colorful, GridTable6ColorfulAccent1, GridTable6ColorfulAccent2, GridTable6ColorfulAccent3, GridTable6ColorfulAccent4, GridTable6ColorfulAccent5, GridTable6ColorfulAccent6, GridTable7Colorful, GridTable7ColorfulAccent1, GridTable7ColorfulAccent2, GridTable7ColorfulAccent3, GridTable7ColorfulAccent4, GridTable7ColorfulAccent5, GridTable7ColorfulAccent6, ListTable1Light, ListTable1LightAccent1, ListTable1LightAccent2, ListTable1LightAccent3, ListTable1LightAccent4, ListTable1LightAccent5, ListTable1LightAccent6, ListTable2, ListTable2Accent1, ListTable2Accent2, ListTable2Accent3, ListTable2Accent4, ListTable2Accent5, ListTable2Accent6, ListTable3, ListTable3Accent1, ListTable3Accent2, ListTable3Accent3, ListTable3Accent4, ListTable3Accent5, ListTable3Accent6, ListTable4, ListTable4Accent1, ListTable4Accent2, ListTable4Accent3, ListTable4Accent4, ListTable4Accent5, ListTable4Accent6, ListTable5Dark, ListTable5DarkAccent1, ListTable5DarkAccent2, ListTable5DarkAccent3, ListTable5DarkAccent4, ListTable5DarkAccent5, ListTable5DarkAccent6, ListTable6Colorful, ListTable6ColorfulAccent1, ListTable6ColorfulAccent2, ListTable6ColorfulAccent3, ListTable6ColorfulAccent4, ListTable6ColorfulAccent5, ListTable6ColorfulAccent6, ListTable7Colorful, ListTable7ColorfulAccent1, ListTable7ColorfulAccent2, ListTable7ColorfulAccent3, ListTable7ColorfulAccent4, ListTable7ColorfulAccent5, ListTable7ColorfulAccent6, OfficeIMOModern

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### CommonParameters
This cmdlet supports the common parameters: -Debug, -ErrorAction, -ErrorVariable, -InformationAction, -InformationVariable, -OutVariable, -OutBuffer, -PipelineVariable, -Verbose, -WarningAction, and -WarningVariable. For more information, see [about_CommonParameters](http://go.microsoft.com/fwlink/?LinkID=113216).

## INPUTS

- `None`

## OUTPUTS

- `OfficeIMO.Pdf.Word.PdfWordExportOptions`

## RELATED LINKS

- None
