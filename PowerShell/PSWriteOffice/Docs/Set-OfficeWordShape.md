---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Set-OfficeWordShape
## SYNOPSIS
Updates OfficeIMO Word shape metadata, sizing, and colors.

## SYNTAX
### Default (Default)
```powershell
Set-OfficeWordShape [-Shape] <WordShape> [-Width <OfficeLength>] [-Height <OfficeLength>] [-Left <OfficeLength>] [-Top <OfficeLength>] [-Rotation <Double>] [-FillColor <OfficeColor>] [-StrokeColor <OfficeColor>] [-StrokeWidth <OfficeLength>] [-Stroked] [-ZIndex <Int32>] [-Title <string>] [-AltText <string>] [-Hidden] [-PassThru] [<CommonParameters>]
```

## DESCRIPTION
Updates OfficeIMO Word shape metadata, sizing, and colors.

## EXAMPLES

### EXAMPLE 1
```powershell
PS> $doc = Open-OfficeWord -Path .\Report.docx
$doc |
    Get-OfficeWordShape |
    Set-OfficeWordShape -FillColor '#fff7e6' -StrokeColor '#fa8c16' -StrokeWidth 1.25 -AltText 'Highlighted callout'
$doc | Save-OfficeWord -Path .\Report-Shapes.docx
```

Updates OfficeIMO shape objects through the pipeline and persists the document with the standard save command.

### EXAMPLE 2
```powershell
PS> $doc = Open-OfficeWord -Path .\Reports\Service-Health.docx
Get-OfficeWordShape -Document $doc | Set-OfficeWordShape -FillColor Success
Save-OfficeWord -Document $doc
Close-OfficeWord -Document $doc
```

Recolors every shape in the service health report after the incident closes.

## PARAMETERS

### -AltText
Shape alternate text metadata.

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

### -FillColor
Fill color. Named colors and hexadecimal values are accepted.

```yaml
Type: OfficeColor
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
Shape height in points.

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
Whether the shape is hidden.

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

### -Left
Anchored left position in points.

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

### -PassThru
Emit the updated shape.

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
Shape rotation in degrees.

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

### -Shape
Shape to update.

```yaml
Type: WordShape
Parameter Sets: Default
Aliases: None
Possible values:

Required: True
Position: 0
Default value: None
Accept pipeline input: True (ByValue)
Accept wildcard characters: False
```

### -StrokeColor
Stroke color. Named colors and hexadecimal values are accepted.

```yaml
Type: OfficeColor
Parameter Sets: Default
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Stroked
Whether the shape stroke is enabled.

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

### -StrokeWidth
Stroke width in points.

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

### -Title
Shape title metadata.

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

### -Top
Anchored top position in points.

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

### -Width
Shape width in points.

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

### -ZIndex
Shape z-index.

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

### CommonParameters
This cmdlet supports the common parameters: -Debug, -ErrorAction, -ErrorVariable, -InformationAction, -InformationVariable, -OutVariable, -OutBuffer, -PipelineVariable, -Verbose, -WarningAction, and -WarningVariable. For more information, see [about_CommonParameters](http://go.microsoft.com/fwlink/?LinkID=113216).

## INPUTS

- `OfficeIMO.Word.WordShape`

## OUTPUTS

- `OfficeIMO.Word.WordShape`

## RELATED LINKS

- None
