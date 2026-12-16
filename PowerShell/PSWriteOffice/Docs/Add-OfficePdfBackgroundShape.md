---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Add-OfficePdfBackgroundShape
## SYNOPSIS
Adds a decorative generated PDF page background shape or band.

## SYNTAX
### Context (Default)
```powershell
Add-OfficePdfBackgroundShape [-Shape] <OfficePdfBackgroundShapeType> [-Left <OfficeLength>] [-Bottom <OfficeLength>] [-Width <OfficeLength>] [-Height <OfficeLength>] [-CornerRadius <OfficeLength>] [-InsetX <OfficeLength>] [-InsetY <OfficeLength>] [-OffsetY <OfficeLength>] [-OffsetX <OfficeLength>] [-FillColor <OfficeColor>] [-StrokeColor <OfficeColor>] [-StrokeWidth <OfficeLength>] [-FillOpacity <Double>] [-StrokeOpacity <Double>] [<CommonParameters>]
```

## DESCRIPTION
Background shapes are intended for subtle page structure such as header bands, side bands, highlight panels, or decorative accents.
They are rendered behind generated content and should usually use restrained opacity values.

## EXAMPLES

### EXAMPLE 1
```powershell
PS> New-OfficePdf -Path .\Report.pdf {
  PdfBackgroundShape -Shape TopBand -Height 86 -FillColor '#DBEAFE' -FillOpacity 0.75
  PdfBackgroundShape -Shape Ellipse -Left 420 -Bottom 650 -Width 96 -Height 72 -FillColor '#99F6E4' -FillOpacity 0.35
  PdfHeading 'Styled report'
}
```

Creates a polished generated page background without hand-drawing PDF primitives.

### EXAMPLE 2
```powershell
PS> New-OfficePdf -Path .\Reports\Customer-Survey.pdf {
    PdfBackgroundShape TopBand -Height 3cm -FillColor '#DBEAFE' -FillOpacity 0.75
    PdfBackgroundShape Ellipse -Left 15cm -Bottom 23cm -Width 3.5cm -Height 2.5cm -FillColor '#99F6E4' -FillOpacity 0.35
    PdfHeading 'Customer survey 2026'
    PdfParagraph '1,248 responses from 14 countries.'
}
```

Layers a translucent band and a soft circle to give generated pages a designed look without images.

## PARAMETERS

### -Bottom
Distance from the bottom edge of the page to an explicit shape; PDF page coordinates start at the bottom.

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

### -CornerRadius
Rounded rectangle or band corner radius in PDF points.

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

### -FillColor
Fill color. Named colors and hexadecimal values are accepted.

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

### -FillOpacity
Fill opacity from 0 to 1.

```yaml
Type: Double
Parameter Sets: Context
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Height
Shape height in PDF points, or band height for top/bottom bands.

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

### -InsetX
Horizontal inset for top/bottom bands in PDF points.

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

### -InsetY
Vertical inset for left/right bands in PDF points.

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

### -Left
Distance from the left edge of the page to an explicit shape.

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

### -OffsetX
Horizontal offset for left/right bands in PDF points.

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

### -OffsetY
Vertical offset for top/bottom bands in PDF points.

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

### -Shape
Shape type to add.

```yaml
Type: OfficePdfBackgroundShapeType
Parameter Sets: Context
Aliases: None
Possible values: Rectangle, RoundedRectangle, Ellipse, TopBand, BottomBand, LeftBand, RightBand

Required: True
Position: 0
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -StrokeColor
Stroke color. Named colors and hexadecimal values are accepted.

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

### -StrokeOpacity
Stroke opacity from 0 to 1.

```yaml
Type: Double
Parameter Sets: Context
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -StrokeWidth
Stroke width in PDF points.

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

### -Width
Shape width in PDF points, or band width for left/right bands.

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

### CommonParameters
This cmdlet supports the common parameters: -Debug, -ErrorAction, -ErrorVariable, -InformationAction, -InformationVariable, -OutVariable, -OutBuffer, -PipelineVariable, -Verbose, -WarningAction, and -WarningVariable. For more information, see [about_CommonParameters](http://go.microsoft.com/fwlink/?LinkID=113216).

## INPUTS

- `None`

## OUTPUTS

- `System.Void`

## RELATED LINKS

- None
