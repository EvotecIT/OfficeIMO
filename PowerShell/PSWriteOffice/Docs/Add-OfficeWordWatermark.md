---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Add-OfficeWordWatermark
## SYNOPSIS
Adds a watermark to the current section or header.

## SYNTAX
### Text (Default)
```powershell
Add-OfficeWordWatermark [-Text] <string> [-Left <OfficeLength>] [-Top <OfficeLength>] [-Rotation <Double>] [-Scale <double>] [-PassThru] [<CommonParameters>]
```

### Image
```powershell
Add-OfficeWordWatermark [-ImagePath] <string> [-Left <OfficeLength>] [-Top <OfficeLength>] [-Rotation <Double>] [-Scale <double>] [-PassThru] [<CommonParameters>]
```

## DESCRIPTION
Supports text or image watermarks using OfficeIMO.Word. A section watermark goes into the page headers of the section and shows on all its pages. Set up different first or even pages before adding it.

## EXAMPLES

### EXAMPLE 1
```powershell
New-OfficeWord -Path .\ProtectedReport.docx {
    Add-OfficeWordParagraph -Text 'Confidential report'
    Add-OfficeWordWatermark -Text 'CONFIDENTIAL' -Scale 1.2
    Protect-OfficeDocument -Restriction ReadOnly -RestrictionPassword 'secret'
}
```

Applies a text watermark to the current section and then protects the document through OfficeIMO settings.

### EXAMPLE 2
```powershell
New-OfficeWord -Path .\DraftReport.docx {
    Add-OfficeWordParagraph -Text 'Draft report'
    Add-OfficeWordWatermark -ImagePath .\Assets\Draft.png -Scale 0.6 -Left 20 -Top 40
}
```

Uses the image watermark path and placement parameters exposed by OfficeIMO.Word.

## PARAMETERS

### -ImagePath
Path to an image watermark, resolved literally against the current PowerShell location.

```yaml
Type: String
Parameter Sets: Image
Aliases: None
Possible values:

Required: True
Position: 0
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Left
Horizontal offset for the watermark.

```yaml
Type: OfficeLength
Parameter Sets: Text, Image
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -PassThru
Emit the created watermark.

```yaml
Type: SwitchParameter
Parameter Sets: Text, Image
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Rotation
Clockwise rotation in degrees; omission keeps the default diagonal.

```yaml
Type: Double
Parameter Sets: Text, Image
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Scale
Scale factor for the watermark.

```yaml
Type: Double
Parameter Sets: Text, Image
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Text
Watermark text.

```yaml
Type: String
Parameter Sets: Text
Aliases: None
Possible values:

Required: True
Position: 0
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Top
Vertical offset for the watermark.

```yaml
Type: OfficeLength
Parameter Sets: Text, Image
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

- `OfficeIMO.Word.WordWatermark`

## RELATED LINKS

- None
