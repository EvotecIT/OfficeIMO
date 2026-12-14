---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# New-OfficeTextPdfOptions
## SYNOPSIS
Creates literal text decoding and PDF layout settings for Convert-OfficeDocument -To Pdf.

## SYNTAX
### Default (Default)
```powershell
New-OfficeTextPdfOptions [-Encoding <Encoding>] [-TabSize <int>] [-MaximumCharacters <int>] [-MaximumPages <int>] [-PdfOptions <PdfCreateOptions>] [<CommonParameters>]
```

## DESCRIPTION
Pass the result to Convert-OfficeDocument -Options when converting plain text files to PDF.

## EXAMPLES

### EXAMPLE 1
```powershell
PS> $options = New-OfficeTextPdfOptions -Encoding utf-16 -TabSize 4
Convert-OfficeDocument -To Pdf -Path .\Report.txt -OutputPath .\Report.pdf -Options $options
```


## PARAMETERS

### -Encoding
Encoding of the text: a name such as utf8 or unicode, a code page number or an Encoding object. Otherwise use a Unicode BOM or strict UTF-8.

```yaml
Type: Encoding
Parameter Sets: Default
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -MaximumCharacters
Maximum decoded and expanded characters.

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

### -MaximumPages
Maximum generated pages.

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
PDF fonts and page geometry; default is ten-point Courier.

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

### -TabSize
Source columns per tab stop.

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

- `None`

## OUTPUTS

- `OfficeIMO.Pdf.PdfTextImportOptions`

## RELATED LINKS

- None
