---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Set-OfficeWordImage
## SYNOPSIS
Updates OfficeIMO Word image sizing, wrapping, crop, and metadata.

## SYNTAX
### Default (Default)
```powershell
Set-OfficeWordImage [-Image] <WordImage> [-Width <OfficeLength>] [-Height <OfficeLength>] [-Wrap <WordTextWrapping>] [-CropTop <Double>] [-CropBottom <Double>] [-CropLeft <Double>] [-CropRight <Double>] [-Rotation <Int32>] [-Opacity <Double>] [-HorizontalFlip] [-VerticalFlip] [-Title <string>] [-AltText <string>] [-Hidden] [-PassThru] [<CommonParameters>]
```

## DESCRIPTION
Updates OfficeIMO Word image sizing, wrapping, crop, and metadata.

## EXAMPLES

### EXAMPLE 1
```powershell
PS> $doc = Open-OfficeWord -Path .\Report.docx
$doc |
    Get-OfficeWordImage |
    Set-OfficeWordImage -Width 320 -Wrap Square -Title 'Report image' -AltText 'Image used in the report'
$doc | Save-OfficeWord -Path .\Report-Images.docx
```

Gets OfficeIMO image objects from an open document, applies thin image metadata and layout updates, and saves the document.

### EXAMPLE 2
```powershell
PS> $doc = Open-OfficeWord -Path .\Guides\New-Laptop-Setup.docx
Get-OfficeWordImage -Document $doc |
    Where-Object { -not $_.AltText } |
    Set-OfficeWordImage -Width 14cm -AltText 'Screenshot of the setup step'
Save-OfficeWord -Document $doc
Close-OfficeWord -Document $doc
```

Gives every image without a description a placeholder text and a consistent width for accessibility review.

## PARAMETERS

### -AltText
Image alternate text metadata.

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

### -CropBottom
Fraction of the source image cut from the bottom edge, from 0 to 1; the displayed frame keeps its size.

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

### -CropLeft
Fraction of the source image cut from the left edge, from 0 to 1; the displayed frame keeps its size.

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

### -CropRight
Fraction of the source image cut from the right edge, from 0 to 1; the displayed frame keeps its size.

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

### -CropTop
Fraction of the source image cut from the top edge, from 0 to 1; the displayed frame keeps its size.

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

### -Height
Image height; numbers mean points and unit suffixes are accepted.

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

### -Hidden
Whether the image is hidden.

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

### -HorizontalFlip
Horizontally flip the image.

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

### -Image
Image to update.

```yaml
Type: WordImage
Parameter Sets: Default
Aliases: None
Possible values:

Required: True
Position: 0
Default value: None
Accept pipeline input: True (ByValue)
Accept wildcard characters: False
```

### -Opacity
Opacity from 0 (transparent) to 1 (opaque).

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

### -PassThru
Emit the updated image.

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

### -Rotation
Image rotation in degrees.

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

### -Title
Image title metadata.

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

### -VerticalFlip
Vertically flip the image.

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

### -Width
Image width; numbers mean points and unit suffixes are accepted.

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

### -Wrap
Text wrapping mode.

```yaml
Type: WordTextWrapping
Parameter Sets: Default
Aliases: None
Possible values: InLineWithText, Square, Tight, Through, TopAndBottom, BehindText, InFrontOfText

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### CommonParameters
This cmdlet supports the common parameters: -Debug, -ErrorAction, -ErrorVariable, -InformationAction, -InformationVariable, -OutVariable, -OutBuffer, -PipelineVariable, -Verbose, -WarningAction, and -WarningVariable. For more information, see [about_CommonParameters](http://go.microsoft.com/fwlink/?LinkID=113216).

## INPUTS

- `OfficeIMO.Word.WordImage`

## OUTPUTS

- `OfficeIMO.Word.WordImage`

## RELATED LINKS

- None
