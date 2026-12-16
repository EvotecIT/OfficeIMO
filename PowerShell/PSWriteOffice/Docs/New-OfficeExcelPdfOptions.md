---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# New-OfficeExcelPdfOptions
## SYNOPSIS
Creates discoverable Excel-to-PDF conversion options for Convert-OfficeDocument -To Pdf.

## SYNTAX
### Default (Default)
```powershell
New-OfficeExcelPdfOptions [-PdfOptions <PdfCreateOptions>] [-Font <string>] [-PageSize <OfficePageSize>] [-MarginLeft <OfficeLength>] [-MarginTop <OfficeLength>] [-MarginRight <OfficeLength>] [-MarginBottom <OfficeLength>] [-WorksheetLayout <ExcelPdfWorksheetLayoutMode>] [-Sheet <OfficeSheetSelector[]>] [-WorksheetFeatures <ExcelPdfWorksheetFeatures>] [-ChartStyle <OfficeChartStyle>] [-ChartLayout <OfficeChartLayout>] [-IncludeSheetHeadings] [-HeaderRowCount <Int32>] [-MaxRowsPerSheet <Int32>] [-WorksheetRead <ExcelPdfWorksheetRead>] [-EmptyCellText <string>] [-AllowSystemFontEmbedding] [-AllowDocumentFontEmbedding] [-ChartFidelity <OfficeChartFidelity>] [<CommonParameters>]
```

## DESCRIPTION
Creates discoverable Excel-to-PDF conversion options for Convert-OfficeDocument -To Pdf.

## EXAMPLES

### EXAMPLE 1
```powershell
$pdf = New-OfficeExcelPdfOptions -Sheet Summary, Orders -WorksheetFeatures PrintAreas, PageSetup, CellStyles, ColumnWidths, RowHeights
Convert-OfficeDocument -Path .\Reports\Q3-Sales.xlsx -OutputPath .\Reports\Q3-Sales.pdf -Options $pdf
```

Converts only the Summary and Orders sheets, honouring the print areas, page setup, cell styles and sizes set in the workbook and ignoring the rest.

### EXAMPLE 2
```powershell
$pdf = New-OfficeExcelPdfOptions -PageSize A4 -MarginLeft 1.5cm -MarginRight 1.5cm
Get-ChildItem -Path .\Reports -Filter *.xlsx |
    Convert-OfficeDocument -To Pdf -OutputDirectory .\Pdf -Options $pdf
```

Converts every workbook in the folder to A4 PDFs; every worksheet feature, such as page setup, headers and repeated titles, is honoured by default.

## PARAMETERS

### -AllowDocumentFontEmbedding
Allow embedding installed fonts selected by a trusted workbook. System-font embedding must also be enabled.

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

### -AllowSystemFontEmbedding
Allow embedding fonts discovered on the current system.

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

### -ChartLayout
Chart layout override.

```yaml
Type: OfficeChartLayout
Parameter Sets: Default
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -ChartStyle
Chart visual style override.

```yaml
Type: OfficeChartStyle
Parameter Sets: Default
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -EmptyCellText
Text used when a worksheet cell is empty.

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

### -Font
Default font family used when the workbook does not specify one.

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

### -HeaderRowCount
Number of leading rows treated as headers.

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

### -IncludeSheetHeadings
Include worksheet row and column headings.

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

### -MarginBottom
Bottom page margin in PDF points.

```yaml
Type: OfficeLength
Parameter Sets: Default
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -MarginLeft
Left page margin in PDF points.

```yaml
Type: OfficeLength
Parameter Sets: Default
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -MarginRight
Right page margin in PDF points.

```yaml
Type: OfficeLength
Parameter Sets: Default
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -MarginTop
Top page margin in PDF points.

```yaml
Type: OfficeLength
Parameter Sets: Default
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -MaxRowsPerSheet
Maximum worksheet rows to read and render.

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

### -PageSize
PDF page size.

```yaml
Type: OfficePageSize
Parameter Sets: Default
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -PdfOptions
Underlying low-level OfficeIMO PDF options.

```yaml
Type: PdfCreateOptions
Parameter Sets: Default
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Sheet
Worksheet names, wildcard patterns or one-based positions. Live worksheet inputs are captured by name for reusable saved conversions.

```yaml
Type: OfficeSheetSelector[]
Parameter Sets: Default
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -WorksheetFeatures
Worksheet features honoured in the PDF: sheet visibility, print areas, page setup, print titles, page breaks,
headers and footers, cell styles, hyperlinks, images, charts, merged cells, column widths, row heights and hidden
rows and columns. Defaults to All; pass a comma-separated list such as CellStyles, Images to honour only those.

```yaml
Type: ExcelPdfWorksheetFeatures
Parameter Sets: Default
Aliases: None
Possible values: None, SheetVisibility, PrintAreas, PageSetup, PrintTitleRows, PrintTitleColumns, PageBreaks, HeadersAndFooters, HeaderFooterImages, CellStyles, Hyperlinks, Images, Charts, MergedCells, ColumnWidths, RowHeights, HiddenRowsAndColumns, All

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -WorksheetLayout
Controls how worksheet content is laid out on PDF pages.

```yaml
Type: ExcelPdfWorksheetLayoutMode
Parameter Sets: Default
Aliases: None
Possible values: WorksheetCanvas, FlowTable

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -WorksheetRead
How much of each worksheet is read. Bounded reads values and direct cell styles only through MaxRowsPerSheet, for large workbooks.

```yaml
Type: ExcelPdfWorksheetRead
Parameter Sets: Default
Aliases: None
Possible values: Full, Bounded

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

- `OfficeIMO.Excel.Pdf.ExcelPdfExportOptions`

## RELATED LINKS

- None
