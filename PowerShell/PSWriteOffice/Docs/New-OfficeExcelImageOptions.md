---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# New-OfficeExcelImageOptions
## SYNOPSIS
Creates Excel rendering settings for Export-OfficeDocumentImage and ConvertTo-OfficeDocumentImage.

## SYNTAX
### Default (Default)
```powershell
New-OfficeExcelImageOptions [-ShowGridlines] [-Content <ExcelImageExportContent>] [-HiddenContent <ExcelHiddenContent>] [-Scope <ExcelImageExportScope>] [-PageBreaks <ExcelImageExportPageBreaks>] [-MaximumRenderedCells <Int32>] [-ChartFidelity <OfficeChartFidelity>] [-MaximumOutputWidth <Int32>] [-MaximumOutputHeight <Int32>] [-MaximumRasterPixelCount <Int64>] [-RasterOverflowBehavior <OfficeRasterOverflowBehavior>] [-MaximumOutputCount <Int32>] [-MaximumTotalRasterPixelCount <Int64>] [-MaximumTotalEncodedBytes <Int64>] [-RenderTimeoutSeconds <Double>] [-MaximumDegreeOfParallelism <Int32>] [-TextShapingLanguage <string>] [-LossPolicy <OfficeLossPolicy>] [<CommonParameters>]
```

## DESCRIPTION
Creates Excel rendering settings for Export-OfficeDocumentImage and ConvertTo-OfficeDocumentImage.

## EXAMPLES

### EXAMPLE 1
```powershell
$image = New-OfficeExcelImageOptions -ShowGridlines
Export-OfficeDocumentImage -Path .\Reports\Q3-Sales.xlsx -Sheet Summary -OutputPath .\Images\Q3-Summary.png -Options $image
```

Renders the Summary sheet to PNG with gridlines shown.

### EXAMPLE 2
```powershell
$image = New-OfficeExcelImageOptions -Content Charts, Images, ConditionalFormatting
Export-OfficeDocumentImage -Path .\Reports\Operations.xlsx -Sheet Dashboard -OutputDirectory .\Site\Images -Scale 2 -Options $image
```

Renders the dashboard at double scale with charts and images, so the PNG stays sharp when embedded in a web page.

### EXAMPLE 3
```powershell
$image = New-OfficeExcelImageOptions -Scope PrintArea -PageBreaks Manual -HiddenContent Sheets
Export-OfficeDocumentImage -Path .\Reports\Operations.xlsx -OutputDirectory .\Print -Options $image
```


## PARAMETERS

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
Worksheet parts to draw: Images, Charts, DrawingObjects, ConditionalFormatting, HyperlinkHints, CommentBodies and HeaderFooterWorkbookPath. Defaults to Default (all but comment bodies and the workbook path).

```yaml
Type: ExcelImageExportContent
Parameter Sets: Default
Aliases: None
Possible values: None, Images, Charts, DrawingObjects, ConditionalFormatting, HyperlinkHints, Default, CommentBodies, HeaderFooterWorkbookPath

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -HiddenContent
Hidden content to render: RowsAndColumns, Sheets or All. Defaults to None.

```yaml
Type: ExcelHiddenContent
Parameter Sets: Default
Aliases: None
Possible values: None, RowsAndColumns, Sheets, All

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -LossPolicy
Report (default) returns content that cannot be drawn exactly as diagnostics; Fail rejects the export instead.

```yaml
Type: OfficeLossPolicy
Parameter Sets: Default
Aliases: None
Possible values: Report, Fail

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -MaximumDegreeOfParallelism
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

### -MaximumOutputCount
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

### -MaximumOutputHeight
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

### -MaximumOutputWidth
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

### -MaximumRasterPixelCount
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

### -MaximumRenderedCells
Maximum worksheet cells materialized for one visual snapshot.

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

### -MaximumTotalEncodedBytes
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

### -MaximumTotalRasterPixelCount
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

### -PageBreaks
Manual splits each sheet into separate images at its manual page breaks. Defaults to None.

```yaml
Type: ExcelImageExportPageBreaks
Parameter Sets: Default
Aliases: None
Possible values: None, Manual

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

### -Scope
What each sheet image covers: UsedRange (default) or PrintArea. Export-OfficeDocumentImage -Range selects a range.

```yaml
Type: ExcelImageExportScope
Parameter Sets: Default
Aliases: None
Possible values: UsedRange, PrintArea, Range

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -ShowGridlines
Renders worksheet gridlines; explicit false hides them.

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

- `OfficeIMO.Excel.ExcelImageExportOptions`

## RELATED LINKS

- None
