---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Add-OfficePdfImage
## SYNOPSIS
Adds a raster image or reusable native visual to PDF content.

## SYNTAX
### Path (Default)
```powershell
Add-OfficePdfImage [-Path] <string> [-Alignment <OfficeAlignment>] [-AltText <string>] [-Link <string>] [-LinkContents <string>] [-Width <OfficeLength>] [-Height <OfficeLength>] [<CommonParameters>]
```

### DocumentPath
```powershell
Add-OfficePdfImage [-Path] <string> -Document <PdfDocument> [-Alignment <OfficeAlignment>] [-AltText <string>] [-Link <string>] [-LinkContents <string>] [-PassThru] [-Width <OfficeLength>] [-Height <OfficeLength>] [<CommonParameters>]
```

### InputObject
```powershell
Add-OfficePdfImage -InputObject <Object> [-Alignment <OfficeAlignment>] [-AltText <string>] [-Link <string>] [-LinkContents <string>] [-SpacingBefore <OfficeLength>] [-SpacingAfter <OfficeLength>] [-SvgPolicy <OfficeVisualSvgPolicy>] [-PointsPerPixel <double>] [-MaxSvgElements <Int32>] [-MaxSvgViewportDimension <Double>] [-MaxSvgViewportPixelCount <Int64>] [-Id <string>] [-Title <string>] [-Width <OfficeLength>] [-Height <OfficeLength>] [<CommonParameters>]
```

### DocumentInputObject
```powershell
Add-OfficePdfImage -InputObject <Object> -Document <PdfDocument> [-Alignment <OfficeAlignment>] [-AltText <string>] [-Link <string>] [-LinkContents <string>] [-SpacingBefore <OfficeLength>] [-SpacingAfter <OfficeLength>] [-PassThru] [-SvgPolicy <OfficeVisualSvgPolicy>] [-PointsPerPixel <double>] [-MaxSvgElements <Int32>] [-MaxSvgViewportDimension <Double>] [-MaxSvgViewportPixelCount <Int64>] [-Id <string>] [-Title <string>] [-Width <OfficeLength>] [-Height <OfficeLength>] [<CommonParameters>]
```

## DESCRIPTION
Adds a raster image or reusable native visual to PDF content.

## EXAMPLES

### EXAMPLE 1
```powershell
New-OfficePdf -Path .\Diagram.pdf {
    PdfImage .\Images\Network-Topology.png
}
```

Adds a PNG at its natural size, scaled down to fit the page width when needed.

### EXAMPLE 2
```powershell
New-OfficePdf -Path .\Reports\Portal-Launch.pdf {
    Set-OfficePdfHeader {
        PdfImage .\Branding\Logo.png -Height 1cm
    }
    PdfHeading 'Customer portal launch'
    PdfImage .\Images\Portal-Home.png -Width 14cm -Alignment Center -AltText 'Portal home page with the new navigation bar'
}
```

Places a fixed-size logo in the header and a centered screenshot with alternative text in the body.

### EXAMPLE 3
```powershell
$svg = Get-Content -Path .\Images\Org-Chart.svg -Raw
$visual = ConvertTo-OfficeVisual -InputObject $svg -AltText 'Organization chart'
New-OfficePdf -Path .\Reports\Org-Chart.pdf {
    PdfHeading 'Organization'
    PdfImage -InputObject $visual -Width 16cm -Alignment Center
}
```

Converts SVG text into a visual and adds it to the flow, for diagrams produced by other tools.

## PARAMETERS

### -Alignment
Horizontal alignment of the image.

```yaml
Type: OfficeAlignment
Parameter Sets: Path, DocumentPath, InputObject, DocumentInputObject
Aliases: None
Possible values: Left, Center, Right, Justify, Start, End, Distribute

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -AltText
Alternative text for screen readers and tagged PDF output.

```yaml
Type: String
Parameter Sets: Path, DocumentPath, InputObject, DocumentInputObject
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Document
Live PDF document; omission uses the enclosing PDF content block.

```yaml
Type: PdfDocument
Parameter Sets: DocumentPath, DocumentInputObject
Aliases: None
Possible values:

Required: True
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Height
Optional output height; numbers mean points and unit suffixes are accepted.

```yaml
Type: OfficeLength
Parameter Sets: Path, DocumentPath, InputObject, DocumentInputObject
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Id
Identifier of the visual, used to find it again in the document.

```yaml
Type: String
Parameter Sets: InputObject, DocumentInputObject
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -InputObject
Image or visual object to add instead of a file.

```yaml
Type: Object
Parameter Sets: InputObject, DocumentInputObject
Aliases: None
Possible values:

Required: True
Position: named
Default value: None
Accept pipeline input: True (ByValue)
Accept wildcard characters: False
```

### -Link
URL the image links to.

```yaml
Type: String
Parameter Sets: Path, DocumentPath, InputObject, DocumentInputObject
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -LinkContents
Description of the link for assistive technology.

```yaml
Type: String
Parameter Sets: Path, DocumentPath, InputObject, DocumentInputObject
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -MaxSvgElements
Largest number of SVG elements accepted before the image is refused.

```yaml
Type: Int32
Parameter Sets: InputObject, DocumentInputObject
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -MaxSvgViewportDimension
Largest SVG viewport width or height accepted before the image is refused.

```yaml
Type: Double
Parameter Sets: InputObject, DocumentInputObject
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -MaxSvgViewportPixelCount
Largest SVG viewport area, in pixels, accepted before the image is refused.

```yaml
Type: Int64
Parameter Sets: InputObject, DocumentInputObject
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -PassThru
Return the PDF document.

```yaml
Type: SwitchParameter
Parameter Sets: DocumentPath, DocumentInputObject
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Path
Image file to add.

```yaml
Type: String
Parameter Sets: Path, DocumentPath
Aliases: None
Possible values:

Required: True
Position: 0
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -PointsPerPixel
Points per image pixel when the image has no physical size.

```yaml
Type: Double
Parameter Sets: InputObject, DocumentInputObject
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -SpacingAfter
Space after the image.

```yaml
Type: OfficeLength
Parameter Sets: InputObject, DocumentInputObject
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -SpacingBefore
Space before the image.

```yaml
Type: OfficeLength
Parameter Sets: InputObject, DocumentInputObject
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -SvgPolicy
How SVG images are placed: PreserveVector keeps vector content, RasterizeWhenNeeded draws a raster image when the SVG can't stay vector.

```yaml
Type: OfficeVisualSvgPolicy
Parameter Sets: InputObject, DocumentInputObject
Aliases: None
Possible values: PreserveVector, RasterizeWhenNeeded

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Title
Title of the visual.

```yaml
Type: String
Parameter Sets: InputObject, DocumentInputObject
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
Parameter Sets: Path, DocumentPath, InputObject, DocumentInputObject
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

- `OfficeIMO.Pdf.PdfDocument`

## RELATED LINKS

- None
