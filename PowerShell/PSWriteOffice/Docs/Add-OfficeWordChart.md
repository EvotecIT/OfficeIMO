---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Add-OfficeWordChart
## SYNOPSIS
Adds a chart to a Word document.

## SYNTAX
### Context (Default)
```powershell
Add-OfficeWordChart -InputObject <Object[]> -Category <string> -Value <string[]> [-Type <OfficeChartType>] [-Width <OfficeLength>] [-Height <OfficeLength>] [-Title <string>] [-SeriesColor <OfficeColor[]>] [-Legend] [-LegendPosition <OfficeChartLegendPosition>] [-CategoryAxisTitle <string>] [-ValueAxisTitle <string>] [-ShowValue] [-ShowCategoryName] [-ShowSeriesName] [-ShowPercent] [-DataLabelPosition <OfficeChartDataLabelPosition>] [-DataLabelNumberFormat <string>] [-DataLabelSeparator <string>] [-FitToPageWidth] [-WidthFraction <double>] [-PassThru] [<CommonParameters>]
```

### Document
```powershell
Add-OfficeWordChart -Document <WordDocument> -InputObject <Object[]> -Category <string> -Value <string[]> [-Type <OfficeChartType>] [-Width <OfficeLength>] [-Height <OfficeLength>] [-Title <string>] [-SeriesColor <OfficeColor[]>] [-Legend] [-LegendPosition <OfficeChartLegendPosition>] [-CategoryAxisTitle <string>] [-ValueAxisTitle <string>] [-ShowValue] [-ShowCategoryName] [-ShowSeriesName] [-ShowPercent] [-DataLabelPosition <OfficeChartDataLabelPosition>] [-DataLabelNumberFormat <string>] [-DataLabelSeparator <string>] [-FitToPageWidth] [-WidthFraction <double>] [-PassThru] [<CommonParameters>]
```

### Paragraph
```powershell
Add-OfficeWordChart -Paragraph <WordParagraph> -InputObject <Object[]> -Category <string> -Value <string[]> [-Type <OfficeChartType>] [-Width <OfficeLength>] [-Height <OfficeLength>] [-Title <string>] [-SeriesColor <OfficeColor[]>] [-Legend] [-LegendPosition <OfficeChartLegendPosition>] [-CategoryAxisTitle <string>] [-ValueAxisTitle <string>] [-ShowValue] [-ShowCategoryName] [-ShowSeriesName] [-ShowPercent] [-DataLabelPosition <OfficeChartDataLabelPosition>] [-DataLabelNumberFormat <string>] [-DataLabelSeparator <string>] [-FitToPageWidth] [-WidthFraction <double>] [-PassThru] [<CommonParameters>]
```

## DESCRIPTION
Creates a Word chart from object data using one category property and one or more numeric series properties.

## EXAMPLES

### EXAMPLE 1
```powershell
PS> $rows = @(
    [pscustomobject]@{ Region = 'North America'; Revenue = 125000; Profit = 42000 }
    [pscustomobject]@{ Region = 'EMEA'; Revenue = 98000; Profit = 31000 }
    [pscustomobject]@{ Region = 'APAC'; Revenue = 143000; Profit = 52000 }
)
New-OfficeWord -Path .\RegionalReport.docx {
    Add-OfficeWordParagraph -Text 'Regional revenue'
    Add-OfficeWordChart -Type Pie -InputObject $rows -Category Region -Value Revenue -Title 'Revenue mix' -FitToPageWidth -WidthFraction 0.75
    Add-OfficeWordChart -Type Bar -InputObject $rows -Category Region -Value Revenue, Profit -Legend -CategoryAxisTitle 'Region' -ValueAxisTitle 'Amount' -ShowValue
}
```

Creates a report with a pie chart and a multi-series bar chart from PowerShell objects.

### EXAMPLE 2
```powershell
PS> $trend = @(
    [pscustomobject]@{ Month = 'Jan'; Sales = 10; Profit = 4 }
    [pscustomobject]@{ Month = 'Feb'; Sales = 12; Profit = 5 }
    [pscustomobject]@{ Month = 'Mar'; Sales = 15; Profit = 7 }
)
$doc = New-OfficeWord -Path .\Trend.docx
Add-OfficeWordChart -Document $doc -Type Line -InputObject $trend -Category Month -Value Sales, Profit -Legend -Title 'Quarter trend'
Save-OfficeWord -Document $doc
```

Creates a multi-series line chart on the document and shows a legend.

## PARAMETERS

### -Category
Property name used for category labels.

```yaml
Type: String
Parameter Sets: Context, Document, Paragraph
Aliases: None
Possible values:

Required: True
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -CategoryAxisTitle
Optional category axis title for charts with axes.

```yaml
Type: String
Parameter Sets: Context, Document, Paragraph
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -DataLabelNumberFormat
Number format for data label values, for example 0.0%.

```yaml
Type: String
Parameter Sets: Context, Document, Paragraph
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -DataLabelPosition
Data label position relative to its point.

```yaml
Type: OfficeChartDataLabelPosition
Parameter Sets: Context, Document, Paragraph
Aliases: None
Possible values: BestFit, Bottom, Center, InsideBase, InsideEnd, Left, OutsideEnd, Right, Top

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -DataLabelSeparator
Separator placed between data label parts.

```yaml
Type: String
Parameter Sets: Context, Document, Paragraph
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Document
Target document that will receive the chart.

```yaml
Type: WordDocument
Parameter Sets: Document
Aliases: None
Possible values:

Required: True
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -FitToPageWidth
Scale the chart width to the page content width.

```yaml
Type: SwitchParameter
Parameter Sets: Context, Document, Paragraph
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Height
Chart height; numbers mean points.

```yaml
Type: OfficeLength
Parameter Sets: Context, Document, Paragraph
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -InputObject
Source objects used to build chart data.

```yaml
Type: Object[]
Parameter Sets: Context, Document, Paragraph
Aliases: Data
Possible values:

Required: True
Position: named
Default value: None
Accept pipeline input: True (ByValue)
Accept wildcard characters: False
```

### -Legend
Add a legend to the chart.

```yaml
Type: SwitchParameter
Parameter Sets: Context, Document, Paragraph
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -LegendPosition
Legend position when -Legend is used.

```yaml
Type: OfficeChartLegendPosition
Parameter Sets: Context, Document, Paragraph
Aliases: None
Possible values: Bottom, TopRight, Left, Right, Top

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Paragraph
Target paragraph used as the chart anchor.

```yaml
Type: WordParagraph
Parameter Sets: Paragraph
Aliases: None
Possible values:

Required: True
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -PassThru
Emit the created chart.

```yaml
Type: SwitchParameter
Parameter Sets: Context, Document, Paragraph
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -SeriesColor
Color values applied to the series in order.

```yaml
Type: OfficeColor[]
Parameter Sets: Context, Document, Paragraph
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -ShowCategoryName
Show each point's category name as a data label.

```yaml
Type: SwitchParameter
Parameter Sets: Context, Document, Paragraph
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -ShowPercent
Show each point's share of the total as a data label (pie and doughnut charts).

```yaml
Type: SwitchParameter
Parameter Sets: Context, Document, Paragraph
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -ShowSeriesName
Show the series name as a data label.

```yaml
Type: SwitchParameter
Parameter Sets: Context, Document, Paragraph
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -ShowValue
Show each point's value as a data label.

```yaml
Type: SwitchParameter
Parameter Sets: Context, Document, Paragraph
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Title
Optional chart title.

```yaml
Type: String
Parameter Sets: Context, Document, Paragraph
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Type
Chart type to create; clustered columns by default.

```yaml
Type: OfficeChartType
Parameter Sets: Context, Document, Paragraph
Aliases: None
Possible values: ColumnClustered, ColumnStacked, ColumnStacked100, BarClustered, BarStacked, BarStacked100, Line, LineStacked, LineStacked100, Area, AreaStacked, AreaStacked100, Scatter, Radar, Pie, Doughnut, Bubble, Column3DClustered, Column3DStacked, Column3DStacked100, Bar3DClustered, Bar3DStacked, Bar3DStacked100, Line3D, Area3D, Area3DStacked, Area3DStacked100, Pie3D, PieOfPie, BarOfPie, Stock, Surface, SurfaceWireframe, SurfaceContour, Funnel, Waterfall, BoxWhisker, Treemap, SurfaceContourWireframe, Sunburst, Histogram, Pareto

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Value
Property names used as numeric series.

```yaml
Type: String[]
Parameter Sets: Context, Document, Paragraph
Aliases: None
Possible values:

Required: True
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -ValueAxisTitle
Optional value axis title for charts with axes.

```yaml
Type: String
Parameter Sets: Context, Document, Paragraph
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Width
Chart width; numbers mean points.

```yaml
Type: OfficeLength
Parameter Sets: Context, Document, Paragraph
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -WidthFraction
Fraction of the page content width to use when -FitToPageWidth is specified.

```yaml
Type: Double
Parameter Sets: Context, Document, Paragraph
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

- `System.Object[]`

## OUTPUTS

- `OfficeIMO.Word.WordChart`

## RELATED LINKS

- None
