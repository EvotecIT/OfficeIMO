---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# New-OfficeWordImageExportOptions
## SYNOPSIS
Creates discoverable page and rendering settings for Export-OfficeDocumentImage when it renders Word documents.

## SYNTAX
### Default (Default)
```powershell
New-OfficeWordImageExportOptions [-MaxOutputWidth <Int32>] [-ChartFidelity <OfficeChartFidelity>] [-MaxOutputHeight <Int32>] [-MaxRasterPixelCount <Int64>] [-RasterOverflowBehavior <OfficeRasterOverflowBehavior>] [-MaxOutputCount <Int32>] [-MaxTotalRasterPixelCount <Int64>] [-MaxTotalEncodedBytes <Int64>] [-RenderTimeoutSeconds <Double>] [-MaxDegreeOfParallelism <Int32>] [-TextShapingLanguage <string>] [-AllowLoss] [<CommonParameters>]
```

## DESCRIPTION
Creates discoverable page and rendering settings for Export-OfficeDocumentImage when it renders Word documents.

## EXAMPLES

### EXAMPLE 1
```powershell
$options = New-OfficeWordImageExportOptions -MaxRasterPixelCount 10000000
Export-OfficeDocumentImage -Path ./Report.docx -Page 1-2 -Dpi 144 -OutputDirectory ./Pages -Options $options
```


### EXAMPLE 2
```powershell
PS> $options = New-OfficeWordImageExportOptions -MaxOutputWidth 800 -RenderTimeoutSeconds 30
Get-ChildItem -Path .\Library -Filter *.docx |
    Export-OfficeDocumentImage -Page 1 -OutputDirectory .\Library\Thumbnails -Options $options
```

Renders capped-size previews of each document with a render timeout, so a bad file cannot stall the batch.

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

- `OfficeIMO.Word.WordImageExportOptions`

## RELATED LINKS

- None
