---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# New-OfficeVisioImageExportOptions
## SYNOPSIS
Creates discoverable page and rendering settings for Export-OfficeDocumentImage when it renders Visio diagrams.

## SYNTAX
### Options (Default)
```powershell
New-OfficeVisioImageExportOptions [-Content <VisioImageContent>] [-NoConnectorLabelOverlapResolution] [-Supersampling <Int32>] [-IncludeSvgXmlDeclaration] [-FontPath <string>] [-Font <string>] [-MaxOutputWidth <Int32>] [-MaxOutputHeight <Int32>] [-MaxRasterPixelCount <Int64>] [-RasterOverflowBehavior <OfficeRasterOverflowBehavior>] [-MaxOutputCount <Int32>] [-MaxTotalRasterPixelCount <Int64>] [-MaxTotalEncodedBytes <Int64>] [-RenderTimeoutSeconds <Double>] [-MaxDegreeOfParallelism <Int32>] [-TextShapingLanguage <string>] [-AllowLoss] [<CommonParameters>]
```

## DESCRIPTION
Creates discoverable page and rendering settings for Export-OfficeDocumentImage when it renders Visio diagrams.

## EXAMPLES

### EXAMPLE 1
```powershell
$options = New-OfficeVisioImageExportOptions -FontPath ./Fonts/Inter.ttf -Font Inter -Content ShapeText, StencilArtwork
Export-OfficeDocumentImage -Path ./Diagram.vsdx -Page 1 -Format Svg -OutputDirectory ./Preview -Options $options
```


### EXAMPLE 2
```powershell
PS> $image = New-OfficeVisioImageExportOptions -FontPath .\Fonts\Inter.ttf -Supersampling 2
Get-ChildItem -Path .\Diagrams -Filter *.vsdx | Export-OfficeDocumentImage -OutputDirectory .\Docs\images -Format Png -BackgroundColor White -Dpi 192 -Options $image
```

Uses the documentation font, supersampling for smooth lines and a white background.

## PARAMETERS

### -AllowLoss
Writes the image when some content cannot be drawn exactly and lists it in the diagnostics. Without it, such an export fails.

```yaml
Type: SwitchParameter
Parameter Sets: Options
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Content
Diagram parts to draw: ShapeText, ConnectorLabels and StencilArtwork. Defaults to All.

```yaml
Type: VisioImageContent
Parameter Sets: Options
Aliases: None
Possible values: None, ShapeText, ConnectorLabels, StencilArtwork, All

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Font
Family name for the FontPath face; shapes that name this family use it directly. Defaults to the file name.

```yaml
Type: String
Parameter Sets: Options
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -FontPath
Literal TrueType or OpenType font file used for text the diagram's own fonts do not cover.

```yaml
Type: String
Parameter Sets: Options
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -IncludeSvgXmlDeclaration
Include an XML declaration in SVG output.

```yaml
Type: SwitchParameter
Parameter Sets: Options
Aliases: None
Possible values:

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
Parameter Sets: Options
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
Parameter Sets: Options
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
Parameter Sets: Options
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
Parameter Sets: Options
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
Parameter Sets: Options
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
Parameter Sets: Options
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
Parameter Sets: Options
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -NoConnectorLabelOverlapResolution
Resolve connector-label overlaps.

```yaml
Type: SwitchParameter
Parameter Sets: Options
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
Parameter Sets: Options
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
Parameter Sets: Options
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Supersampling
Raster supersampling factor.

```yaml
Type: Int32
Parameter Sets: Options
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
Parameter Sets: Options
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

- `OfficeIMO.Visio.VisioImageExportOptions`

## RELATED LINKS

- None
