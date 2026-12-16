---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# New-OfficeRtfPdfOptions
## SYNOPSIS
Creates discoverable RTF-to-PDF conversion options for Convert-OfficeDocument -To Pdf.

## SYNTAX
### Default (Default)
```powershell
New-OfficeRtfPdfOptions [-PdfOptions <PdfCreateOptions>] [-Content <RtfPdfContent>] [-DefaultImageWidth <OfficeLength>] [-DefaultImageHeight <OfficeLength>] [-MaxSystemFontFamilies <Int32>] [-AllowSystemFontEmbedding] [-AllowDocumentFontEmbedding] [<CommonParameters>]
```

## DESCRIPTION
Pass the result to Convert-OfficeDocument -Options when converting RTF files to PDF.

## EXAMPLES

### EXAMPLE 1
```powershell
PS> $options = New-OfficeRtfPdfOptions -Content Notes, Metadata -MaxSystemFontFamilies 32
Convert-OfficeDocument -To Pdf -Path .\Report.rtf -OutputPath .\Report.pdf -Options $options
```


### EXAMPLE 2
```powershell
PS> $pdf = New-OfficeRtfPdfOptions -AllowDocumentFontEmbedding -DefaultImageWidth 12cm
Convert-OfficeDocument -Path .\Correspondence\*.rtf -To Pdf -OutputDirectory .\Archive\Pdf -Options $pdf
```

Embeds the fonts the documents use and gives images without a size a default width.

## PARAMETERS

### -AllowDocumentFontEmbedding
Allow embedding fonts referenced by the RTF document.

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

### -Content
Document content drawn in the PDF: Images, Tables, HeaderFooters, Notes, Metadata and HiddenText. Defaults to
Default (everything except hidden text); All adds hidden text.

```yaml
Type: RtfPdfContent
Parameter Sets: Default
Aliases: None
Possible values: None, Images, Tables, HeaderFooters, Notes, Metadata, Default, HiddenText, All

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -DefaultImageHeight
Fallback image height in PDF points.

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

### -DefaultImageWidth
Fallback image width in PDF points.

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

### -MaxSystemFontFamilies
Maximum number of system font families to discover.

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

### CommonParameters
This cmdlet supports the common parameters: -Debug, -ErrorAction, -ErrorVariable, -InformationAction, -InformationVariable, -OutVariable, -OutBuffer, -PipelineVariable, -Verbose, -WarningAction, and -WarningVariable. For more information, see [about_CommonParameters](http://go.microsoft.com/fwlink/?LinkID=113216).

## INPUTS

- `None`

## OUTPUTS

- `OfficeIMO.Rtf.Pdf.RtfPdfExportOptions`

## RELATED LINKS

- None
