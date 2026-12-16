---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# New-OfficePowerPointImageExportOptions
## SYNOPSIS
Creates discoverable slide rendering settings for Export-OfficeDocumentImage.

## SYNTAX
### Default (Default)
```powershell
New-OfficePowerPointImageExportOptions [-Content <PowerPointSlideImageContent>] [-ChartFidelity <OfficeChartFidelity>] [-MaxOutputWidth <Int32>] [-MaxOutputHeight <Int32>] [-MaxRasterPixelCount <Int64>] [-RasterOverflowBehavior <OfficeRasterOverflowBehavior>] [-MaxOutputCount <Int32>] [-MaxTotalRasterPixelCount <Int64>] [-MaxTotalEncodedBytes <Int64>] [-RenderTimeoutSeconds <Double>] [-MaxDegreeOfParallelism <Int32>] [-TextShapingLanguage <string>] [-AllowLoss] [<CommonParameters>]
```

## DESCRIPTION
Pass the result to Export-OfficeDocumentImage or ConvertTo-OfficeDocumentImage -Options when rendering slides.

## EXAMPLES

### EXAMPLE 1
```powershell
$options = New-OfficePowerPointImageExportOptions -Content Background, AutoShapes, SmartArt, TextBoxes, Tables, Charts
Export-OfficeDocumentImage -Path ./Deck.pptx -Page 1,3 -OutputDirectory ./Slides -Options $options
```


### EXAMPLE 2
```powershell
$options = New-OfficePowerPointImageExportOptions -Content All
Export-OfficeDocumentImage -Path ./Deck.pptx -OutputDirectory ./Slides -Options $options
```


## PARAMETERS

### -AllowLoss
Writes the image when some content cannot be drawn exactly and lists it in the diagnostics. Without it, such an export fails.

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

### -ChartFidelity
Chart handling: Strict (default) skips charts with formatting that cannot be drawn exactly; BestEffort draws the closest approximation and reports chart-approximation warnings.

```yaml
Type: OfficeChartFidelity
Parameter Sets: Default
Aliases: None
Possible values: Strict, BestEffort

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Content
Slide parts to draw. Defaults to Visible (background and every shape kind); add HiddenShapes or HiddenSlides, or use All.

```yaml
Type: PowerPointSlideImageContent
Parameter Sets: Default
Aliases: None
Possible values: None, Background, Pictures, AutoShapes, SmartArt, TextBoxes, Tables, Charts, Shapes, Visible, HiddenShapes, HiddenSlides, All

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -MaxDegreeOfParallelism
Maximum independent renders processed concurrently.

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

### -MaxOutputCount
Maximum images accepted from one batch export.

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

### -MaxOutputHeight
Maximum output height in pixels.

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

### -MaxOutputWidth
Maximum output width in pixels.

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

### -MaxRasterPixelCount
Maximum pixels allocated for one raster image.

```yaml
Type: Int64
Parameter Sets: Default
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -MaxTotalEncodedBytes
Maximum aggregate encoded bytes accepted from one batch.

```yaml
Type: Int64
Parameter Sets: Default
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -MaxTotalRasterPixelCount
Maximum aggregate raster pixels accepted from one batch.

```yaml
Type: Int64
Parameter Sets: Default
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -RasterOverflowBehavior
Reduce or reject oversized raster output.

```yaml
Type: OfficeRasterOverflowBehavior
Parameter Sets: Default
Aliases: None
Possible values: ReduceScale, Throw

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -RenderTimeoutSeconds
Maximum seconds allowed for one render.

```yaml
Type: Double
Parameter Sets: Default
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -TextShapingLanguage
BCP 47 language hint for text shaping.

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

### CommonParameters
This cmdlet supports the common parameters: -Debug, -ErrorAction, -ErrorVariable, -InformationAction, -InformationVariable, -OutVariable, -OutBuffer, -PipelineVariable, -Verbose, -WarningAction, and -WarningVariable. For more information, see [about_CommonParameters](http://go.microsoft.com/fwlink/?LinkID=113216).

## INPUTS

- `None`

## OUTPUTS

- `OfficeIMO.PowerPoint.PowerPointImageExportOptions`

## RELATED LINKS

- None
