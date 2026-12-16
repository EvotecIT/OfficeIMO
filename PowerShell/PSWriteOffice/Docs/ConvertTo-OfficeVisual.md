---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# ConvertTo-OfficeVisual
## SYNOPSIS
Converts a ChartForgeX visual artifact into a reusable OfficeIMO representation.

## SYNTAX
### Visual (Default)
```powershell
ConvertTo-OfficeVisual [-InputObject] <Object> [-AltText <string>] [-SvgPolicy <OfficeVisualSvgPolicy>] [-Width <OfficeLength>] [-Height <OfficeLength>] [-PointsPerPixel <double>] [-MaxSvgElements <Int32>] [-MaxSvgViewportDimension <Double>] [-MaxSvgViewportPixelCount <Int64>] [-Id <string>] [-Title <string>] [<CommonParameters>]
```

## DESCRIPTION
Converts a ChartForgeX visual artifact into a reusable OfficeIMO representation.

## EXAMPLES

### EXAMPLE 1
```powershell
PS> $officeVisual = $artifact | ConvertTo-OfficeVisual -Width 420 -SvgPolicy RasterizeWhenNeeded
```

Creates one fidelity report and placement payload that can be reused in Word, Excel, PowerPoint, and PDF.

### EXAMPLE 2
```powershell
PS> $logo = Get-Item -Path .\Brand\Logo.svg | ConvertTo-OfficeVisual -Width 4cm -AltText 'Northwind logo'
New-OfficeWord -Path .\Reports\Brand-Update.docx {
    WordImage -InputObject $logo
    WordHeading 'Brand update'
    WordParagraph 'The refreshed logo is used in every template from 1 November.'
}
New-OfficePowerPoint -Path .\Decks\Brand-Update.pptx {
    PowerPointSlide -Title 'Our new logo' {
        PowerPointImage -InputObject $logo
    }
}
```

Converts the logo once and places the same visual in a Word brief and on a slide.

## PARAMETERS

### -AltText
Accessible description for the visual or placed image.

```yaml
Type: String
Parameter Sets: Visual
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Height
Optional output height; numbers mean points and unit suffixes are accepted.

```yaml
Type: OfficeLength
Parameter Sets: Visual
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Id
Optional stable identifier for an SVG file input.

```yaml
Type: String
Parameter Sets: Visual
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -InputObject
ChartForgeX VisualArtifact, OfficeVisualSource, prepared conversion, or portable SVG file path.

```yaml
Type: Object
Parameter Sets: Visual
Aliases: None
Possible values:

Required: True
Position: 0
Default value: None
Accept pipeline input: True (ByValue)
Accept wildcard characters: False
```

### -MaxSvgElements
Optional OfficeIMO SVG import element limit.

```yaml
Type: Int32
Parameter Sets: Visual
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -MaxSvgViewportDimension
Optional maximum SVG viewport width or height. Increase the safe default only for trusted input.

```yaml
Type: Double
Parameter Sets: Visual
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -MaxSvgViewportPixelCount
Optional maximum SVG viewport area in pixels. Increase the safe default only for trusted input.

```yaml
Type: Int64
Parameter Sets: Visual
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -PointsPerPixel
Conversion factor from ChartForgeX pixels to Office points.

```yaml
Type: Double
Parameter Sets: Visual
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -SvgPolicy
SVG fidelity policy used by OfficeIMO.ChartForgeX.

```yaml
Type: OfficeVisualSvgPolicy
Parameter Sets: Visual
Aliases: None
Possible values: PreserveVector, RasterizeWhenNeeded

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Title
Optional title for an SVG file input.

```yaml
Type: String
Parameter Sets: Visual
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Width
Optional output width; numbers mean points and unit suffixes are accepted.

```yaml
Type: OfficeLength
Parameter Sets: Visual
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

- `System.Object`

## OUTPUTS

- `OfficeIMO.ChartForgeX.OfficeVisualConversionResult`

## RELATED LINKS

- None
