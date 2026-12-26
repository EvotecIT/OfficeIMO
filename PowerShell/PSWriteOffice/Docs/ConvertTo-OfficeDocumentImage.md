---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# ConvertTo-OfficeDocumentImage
## SYNOPSIS
Renders native pages, slides, sheets, ranges or charts to image results without writing files.

## SYNTAX
### Path (Default)
```powershell
ConvertTo-OfficeDocumentImage [-Path] <string[]> [-Page <OfficePageRange>] [-Format <OfficeImageExportFormat>] [-Dpi <double>] [-Scale <double>] [-BackgroundColor <OfficeColor>] [-Options <Object[]>] [-Password <securestring>] [-ThrottleLimit <int>] [<CommonParameters>]
```

### PathSheet
```powershell
ConvertTo-OfficeDocumentImage [-Path] <string[]> -Sheet <OfficeSheetSelector[]> [-Format <OfficeImageExportFormat>] [-Dpi <double>] [-Scale <double>] [-BackgroundColor <OfficeColor>] [-Options <Object[]>] [-Password <securestring>] [-ThrottleLimit <int>] [<CommonParameters>]
```

### PathRange
```powershell
ConvertTo-OfficeDocumentImage [-Path] <string[]> -Range <string> [-Sheet <OfficeSheetSelector[]>] [-Format <OfficeImageExportFormat>] [-Dpi <double>] [-Scale <double>] [-BackgroundColor <OfficeColor>] [-Options <Object[]>] [-Password <securestring>] [-ThrottleLimit <int>] [<CommonParameters>]
```

### PathChart
```powershell
ConvertTo-OfficeDocumentImage [-Path] <string[]> -Chart <string> [-Sheet <OfficeSheetSelector[]>] [-Format <OfficeImageExportFormat>] [-Dpi <double>] [-Scale <double>] [-BackgroundColor <OfficeColor>] [-Options <Object[]>] [-Password <securestring>] [-ThrottleLimit <int>] [<CommonParameters>]
```

### LiteralPath
```powershell
ConvertTo-OfficeDocumentImage -LiteralPath <string[]> [-Page <OfficePageRange>] [-Format <OfficeImageExportFormat>] [-Dpi <double>] [-Scale <double>] [-BackgroundColor <OfficeColor>] [-Options <Object[]>] [-Password <securestring>] [-ThrottleLimit <int>] [<CommonParameters>]
```

### LiteralPathSheet
```powershell
ConvertTo-OfficeDocumentImage -LiteralPath <string[]> -Sheet <OfficeSheetSelector[]> [-Format <OfficeImageExportFormat>] [-Dpi <double>] [-Scale <double>] [-BackgroundColor <OfficeColor>] [-Options <Object[]>] [-Password <securestring>] [-ThrottleLimit <int>] [<CommonParameters>]
```

### LiteralPathRange
```powershell
ConvertTo-OfficeDocumentImage -LiteralPath <string[]> -Range <string> [-Sheet <OfficeSheetSelector[]>] [-Format <OfficeImageExportFormat>] [-Dpi <double>] [-Scale <double>] [-BackgroundColor <OfficeColor>] [-Options <Object[]>] [-Password <securestring>] [-ThrottleLimit <int>] [<CommonParameters>]
```

### LiteralPathChart
```powershell
ConvertTo-OfficeDocumentImage -LiteralPath <string[]> -Chart <string> [-Sheet <OfficeSheetSelector[]>] [-Format <OfficeImageExportFormat>] [-Dpi <double>] [-Scale <double>] [-BackgroundColor <OfficeColor>] [-Options <Object[]>] [-Password <securestring>] [-ThrottleLimit <int>] [<CommonParameters>]
```

### Document
```powershell
ConvertTo-OfficeDocumentImage [-Document] <Object> [-Page <OfficePageRange>] [-Format <OfficeImageExportFormat>] [-Dpi <double>] [-Scale <double>] [-BackgroundColor <OfficeColor>] [-Options <Object[]>] [-Password <securestring>] [<CommonParameters>]
```

### DocumentSheet
```powershell
ConvertTo-OfficeDocumentImage [-Document] <Object> -Sheet <OfficeSheetSelector[]> [-Format <OfficeImageExportFormat>] [-Dpi <double>] [-Scale <double>] [-BackgroundColor <OfficeColor>] [-Options <Object[]>] [-Password <securestring>] [<CommonParameters>]
```

### DocumentRange
```powershell
ConvertTo-OfficeDocumentImage [-Document] <Object> -Range <string> [-Sheet <OfficeSheetSelector[]>] [-Format <OfficeImageExportFormat>] [-Dpi <double>] [-Scale <double>] [-BackgroundColor <OfficeColor>] [-Options <Object[]>] [-Password <securestring>] [<CommonParameters>]
```

### DocumentChart
```powershell
ConvertTo-OfficeDocumentImage [-Document] <Object> -Chart <string> [-Sheet <OfficeSheetSelector[]>] [-Format <OfficeImageExportFormat>] [-Dpi <double>] [-Scale <double>] [-BackgroundColor <OfficeColor>] [-Options <Object[]>] [-Password <securestring>] [<CommonParameters>]
```

### Text
```powershell
ConvertTo-OfficeDocumentImage [-Text] <string> -From <string> [-Page <OfficePageRange>] [-Format <OfficeImageExportFormat>] [-Dpi <double>] [-Scale <double>] [-BackgroundColor <OfficeColor>] [-Options <Object[]>] [-Password <securestring>] [<CommonParameters>]
```

## DESCRIPTION
Renders native pages, slides, sheets, ranges or charts to image results without writing files.

## EXAMPLES

### EXAMPLE 1
```powershell
ConvertTo-OfficeDocumentImage -Path ./review.pptx -Page 1-3 -Format Svg | Select-Object Name, Width, Height
```


### EXAMPLE 2
```powershell
ConvertTo-OfficeDocumentImage -Text '<h1>Service status</h1>' -From Html
```


## PARAMETERS

### -BackgroundColor
Image background, including Transparent.

```yaml
Type: OfficeColor
Parameter Sets: Path, PathSheet, PathRange, PathChart, LiteralPath, LiteralPathSheet, LiteralPathRange, LiteralPathChart, Document, DocumentSheet, DocumentRange, DocumentChart, Text
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Chart
A chart name in the selected Excel sheets, a Word document or PowerPoint slides; excludes Range and Page.

```yaml
Type: String
Parameter Sets: PathChart, LiteralPathChart, DocumentChart
Aliases: None
Possible values:

Required: True
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Document
Caller-owned native document, including current unsaved content.

```yaml
Type: Object
Parameter Sets: Document, DocumentSheet, DocumentRange, DocumentChart
Aliases: None
Possible values:

Required: True
Position: 0
Default value: None
Accept pipeline input: True (ByValue)
Accept wildcard characters: False
```

### -Dpi
Image resolution in dots per inch, the same as Scale times 96; omitted values retain native options.

```yaml
Type: Double
Parameter Sets: Path, PathSheet, PathRange, PathChart, LiteralPath, LiteralPathSheet, LiteralPathRange, LiteralPathChart, Document, DocumentSheet, DocumentRange, DocumentChart, Text
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Format
Output image encoding. File destinations infer it when omitted.

```yaml
Type: OfficeImageExportFormat
Parameter Sets: Path, PathSheet, PathRange, PathChart, LiteralPath, LiteralPathSheet, LiteralPathRange, LiteralPathChart, Document, DocumentSheet, DocumentRange, DocumentChart, Text
Aliases: None
Possible values: Png, Svg, Jpeg, Tiff, Webp, Bmp, Pbm, Tga, Icon, Gif, Avif

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -From
Markup source format; use Html.

```yaml
Type: String
Parameter Sets: Text
Aliases: None
Possible values:

Required: True
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -LiteralPath
Literal paths; accepts FileInfo, PSPath and FullName properties.

```yaml
Type: String[]
Parameter Sets: LiteralPath, LiteralPathSheet, LiteralPathRange, LiteralPathChart
Aliases: PSPath, FullName
Possible values:

Required: True
Position: named
Default value: None
Accept pipeline input: True (ByPropertyName)
Accept wildcard characters: False
```

### -Options
Native image/load options or hashtables, routed to the selected source formats.

```yaml
Type: Object[]
Parameter Sets: Path, PathSheet, PathRange, PathChart, LiteralPath, LiteralPathSheet, LiteralPathRange, LiteralPathChart, Document, DocumentSheet, DocumentRange, DocumentChart, Text
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Page
One-based pages, slides or diagram pages. Cannot be combined with Excel selectors.

```yaml
Type: OfficePageRange
Parameter Sets: Path, LiteralPath, Document, Text
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Password
Password used only when opening encrypted source files.

```yaml
Type: SecureString
Parameter Sets: Path, PathSheet, PathRange, PathChart, LiteralPath, LiteralPathSheet, LiteralPathRange, LiteralPathChart, Document, DocumentSheet, DocumentRange, DocumentChart, Text
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Path
Input paths, with FileSystem wildcard expansion.

```yaml
Type: String[]
Parameter Sets: Path, PathSheet, PathRange, PathChart
Aliases: None
Possible values:

Required: True
Position: 0
Default value: None
Accept pipeline input: True (ByValue)
Accept wildcard characters: True
```

### -Range
An A1 range in the selected Excel sheets; excludes Chart and Page.

```yaml
Type: String
Parameter Sets: PathRange, LiteralPathRange, DocumentRange
Aliases: None
Possible values:

Required: True
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Scale
Image scale, where 1 is 96 DPI in every format; omitted values retain native options.

```yaml
Type: Double
Parameter Sets: Path, PathSheet, PathRange, PathChart, LiteralPath, LiteralPathSheet, LiteralPathRange, LiteralPathChart, Document, DocumentSheet, DocumentRange, DocumentChart, Text
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Sheet
Excel worksheets by name, one-based position or native sheet object.

```yaml
Type: OfficeSheetSelector[]
Parameter Sets: PathSheet, PathRange, PathChart, LiteralPathSheet, LiteralPathRange, LiteralPathChart, DocumentSheet, DocumentRange, DocumentChart
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Text
Literal HTML markup.

```yaml
Type: String
Parameter Sets: Text
Aliases: None
Possible values:

Required: True
Position: 0
Default value: None
Accept pipeline input: True (ByValue)
Accept wildcard characters: False
```

### -ThrottleLimit
Maximum number of input files processed concurrently.

```yaml
Type: Int32
Parameter Sets: Path, PathSheet, PathRange, PathChart, LiteralPath, LiteralPathSheet, LiteralPathRange, LiteralPathChart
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

- `System.String[]`
- `System.Object`
- `System.String`

## OUTPUTS

- `OfficeIMO.OfficeImageExportResult`

## RELATED LINKS

- None
