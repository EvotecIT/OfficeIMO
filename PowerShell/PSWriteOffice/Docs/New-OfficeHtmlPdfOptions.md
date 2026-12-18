---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# New-OfficeHtmlPdfOptions
## SYNOPSIS
Creates HTML-to-PDF options for Convert-OfficeDocument -To Pdf.

## SYNTAX
### Default (Default)
```powershell
New-OfficeHtmlPdfOptions [-BaseOptions <HtmlPdfExportOptions>] [-PdfOptions <PdfCreateOptions>] [-Font <string>] [-Margin <OfficeLength>] [-IncludeLocalResources] [-NoInteractiveFormControls] [<CommonParameters>]
```

## DESCRIPTION
Creates HTML-to-PDF options for Convert-OfficeDocument -To Pdf.

## EXAMPLES

### EXAMPLE 1
```powershell
Convert-OfficeDocument -Path .\Report.html -To Pdf -OutputPath .\Report.pdf -Options (New-OfficeHtmlPdfOptions -Margin 2cm)
```


### EXAMPLE 2
```powershell
$pdf = New-OfficeHtmlPdfOptions -Font 'Segoe UI' -Margin 18mm -IncludeLocalResources -NoInteractiveFormControls
Convert-OfficeDocument -Path .\Reports\Weekly-Status.html -To Pdf -OutputPath .\Reports\Weekly-Status.pdf -Options $pdf
```

Includes local images and stylesheets, uses the house font and leaves form fields out.

## PARAMETERS

### -BaseOptions
Existing options to start from; they are copied, not changed.

```yaml
Type: HtmlPdfExportOptions
Parameter Sets: Default
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: True (ByValue)
Accept wildcard characters: False
```

### -Font
Default font family for text without a font.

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

### -IncludeLocalResources
Allow the HTML to load images and stylesheets from local files.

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

### -Margin
Page margin on all sides.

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

### -NoInteractiveFormControls
Render form controls as static content instead of PDF form fields.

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

### -PdfOptions
PDF creation settings for the output document.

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

- `OfficeIMO.Html.Pdf.HtmlPdfExportOptions`

## OUTPUTS

- `OfficeIMO.Html.Pdf.HtmlPdfExportOptions`

## RELATED LINKS

- None
