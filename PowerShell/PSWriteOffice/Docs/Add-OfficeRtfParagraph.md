---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Add-OfficeRtfParagraph
## SYNOPSIS
Adds a paragraph to an RTF document.

## SYNTAX
### Context (Default)
```powershell
Add-OfficeRtfParagraph [-Text] <string> [-Bold] [-Italic] [-Underline <OfficeTextDecorationStyle>] [-Strikethrough] [-Font <string>] [-Size <OfficeLength>] [-Color <OfficeColor>] [-Link <string>] [-LinkBookmark <string>] [-Alignment <OfficeAlignment>] [-PassThru] [<CommonParameters>]
```

### Document
```powershell
Add-OfficeRtfParagraph [-Text] <string> [-Bold] [-Italic] [-Underline <OfficeTextDecorationStyle>] [-Strikethrough] [-Font <string>] [-Size <OfficeLength>] [-Color <OfficeColor>] [-Link <string>] [-LinkBookmark <string>] [-Alignment <OfficeAlignment>] [-PassThru] [-Document <RtfDocument>] [<CommonParameters>]
```

## DESCRIPTION
Adds a paragraph to an RTF document.

## EXAMPLES

### EXAMPLE 1
```powershell
$rtf = New-OfficeRtf
Add-OfficeRtfParagraph -Document $rtf -Text 'Maintenance completed.'
Save-OfficeRtf -Document $rtf -Path .\Notes\Maintenance.rtf
```


### EXAMPLE 2
```powershell
$letter = Open-OfficeRtf -Path .\Letters\Renewal.rtf
$letter | Add-OfficeRtfParagraph -Text 'Kind regards,'
$letter | Add-OfficeRtfParagraph -Text 'Service Desk' -Bold
Save-OfficeRtf -Document $letter
```

Open the letter, add closing lines and save it back.

## PARAMETERS

### -Alignment
Paragraph alignment.

```yaml
Type: OfficeAlignment
Parameter Sets: Context, Document
Aliases: None
Possible values: Left, Center, Right, Justify, Start, End, Distribute

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Bold
Make the text bold.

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

### -Color
Opaque RGB text color, including CSS names and theme roles.

```yaml
Type: OfficeColor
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
Live RTF document; omission uses the enclosing RTF content block.

```yaml
Type: RtfDocument
Parameter Sets: Document
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: True (ByValue)
Accept wildcard characters: False
```

### -Font
Font family registered in the document font table.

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

### -Italic
Make the text italic.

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

### -Link
Absolute URL the paragraph text links to, written as a native RTF HYPERLINK field.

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

### -LinkBookmark
Bookmark in this document the paragraph text links to, written as a HYPERLINK \l field.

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

### -PassThru
Return the paragraph this command added.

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

### -Size
Font size; a number means points.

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

### -Strikethrough
Apply strikethrough; explicit false clears it.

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
Paragraph text.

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

### -Underline
Native RTF underline variant.

```yaml
Type: OfficeTextDecorationStyle
Parameter Sets: Context, Document
Aliases: None
Possible values: None, Single, Double, Dotted, Dashed, Wavy, Words, Thick, DottedHeavy, DashedHeavy, DashedLong, DashedLongHeavy, DotDash, DotDashHeavy, DotDotDash, DotDotDashHeavy, WavyHeavy, WavyDouble, SingleAccounting, DoubleAccounting

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### CommonParameters
This cmdlet supports the common parameters: -Debug, -ErrorAction, -ErrorVariable, -InformationAction, -InformationVariable, -OutVariable, -OutBuffer, -PipelineVariable, -Verbose, -WarningAction, and -WarningVariable. For more information, see [about_CommonParameters](http://go.microsoft.com/fwlink/?LinkID=113216).

## INPUTS

- `OfficeIMO.Rtf.RtfDocument`

## OUTPUTS

- `OfficeIMO.Rtf.RtfParagraph`

## RELATED LINKS

- None
