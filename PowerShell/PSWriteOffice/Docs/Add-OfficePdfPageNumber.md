---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Add-OfficePdfPageNumber
## SYNOPSIS
Inserts a live page number (optionally 'of total') inside Set-OfficePdfHeader or PdfFooter.

## SYNTAX
### Context (Default)
```powershell
Add-OfficePdfPageNumber [-IncludeTotal] [-Separator <string>] [-Bold] [-Italic] [-Strikethrough] [-Underline <OfficeTextDecorationStyle>] [-Color <OfficeColor>] [-BackgroundColor <OfficeColor>] [-Font <string>] [-Size <OfficeLength>] [-Baseline <OfficeTextBaseline>] [<CommonParameters>]
```

## DESCRIPTION
Inserts a live page number (optionally 'of total') inside PdfHeader or PdfFooter.

## EXAMPLES

### EXAMPLE 1
```powershell
New-OfficePdf -Path .\Numbered.pdf {
    Set-OfficePdfFooter {
        PdfText 'Page '
        PdfPageNumber -IncludeTotal
    }
    PdfParagraph 'Body text.'
}
```


### EXAMPLE 2
```powershell
New-OfficePdf -Path .\Reports\Pricing-2027.pdf {
    Set-OfficePdfFooter -Alignment Right {
        PdfText 'Confidential - Northwind Traders - ' -Color TextMuted
        PdfPageNumber -IncludeTotal -Separator ' / ' -Bold
    }
    PdfHeading 'Pricing 2027'
}
```

Combines a confidentiality label with a bold page number and a slash separator, aligned right.

## PARAMETERS

### -BackgroundColor
Background color as a color name, hex value or theme role.

```yaml
Type: OfficeColor
Parameter Sets: Context
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Baseline
Superscript or subscript positioning.

```yaml
Type: OfficeTextBaseline
Parameter Sets: Context
Aliases: None
Possible values: Normal, Superscript, Subscript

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
Parameter Sets: Context
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Color
Text color as a color name, hex value or theme role.

```yaml
Type: OfficeColor
Parameter Sets: Context
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Font
Font family name or standard PDF font; completes from the theme and registered fonts.

```yaml
Type: String
Parameter Sets: Context
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -IncludeTotal
Add the total page count after the page number, as in 3 / 10.

```yaml
Type: SwitchParameter
Parameter Sets: Context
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
Parameter Sets: Context
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Separator
Text between the page number and the total; / by default.

```yaml
Type: String
Parameter Sets: Context
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Size
Font size; numbers are points and explicit units such as 12pt are accepted.

```yaml
Type: OfficeLength
Parameter Sets: Context
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Strikethrough
Strike through the text.

```yaml
Type: SwitchParameter
Parameter Sets: Context
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Underline
Shared underline style; bare -Underline means Single.

```yaml
Type: OfficeTextDecorationStyle
Parameter Sets: Context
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

- `None`

## OUTPUTS

- `System.Void`

## RELATED LINKS

- None
