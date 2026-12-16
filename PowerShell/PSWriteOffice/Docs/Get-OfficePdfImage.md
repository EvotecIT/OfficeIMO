---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Get-OfficePdfImage
## SYNOPSIS
Lists the image resources of a PDF. Use Export-OfficePdfImage to write them to files.

## SYNTAX
### Path (Default)
```powershell
Get-OfficePdfImage [-Path] <string[]> [-Password <securestring>] [-IgnorePermissionRestrictions] [-LoadOptions <PdfLoadOptions>] [-Page <OfficePageRange>] [<CommonParameters>]
```

### LiteralPath
```powershell
Get-OfficePdfImage -LiteralPath <string[]> [-Password <securestring>] [-IgnorePermissionRestrictions] [-LoadOptions <PdfLoadOptions>] [-Page <OfficePageRange>] [<CommonParameters>]
```

### Document
```powershell
Get-OfficePdfImage -Document <PdfDocument> [-Page <OfficePageRange>] [<CommonParameters>]
```

## DESCRIPTION
Lists image resources, or extracts them with -OutputDirectory.

## EXAMPLES

### EXAMPLE 1
```powershell
Get-OfficePdfImage -Path ./report.pdf -Page 1-2
```


### EXAMPLE 2
```powershell
PS> Get-OfficePdfImage -Path .\Marketing\Catalog-2026.pdf -Page '3-18' | Measure-Object
            Export-OfficePdfImage -Path .\Marketing\Catalog-2026.pdf -Page '3-18' -OutputDirectory .\Marketing\Photos -BaseName 'catalog-2026'
```

Counts the images on the catalog pages, then saves them to a folder with a common file name prefix.

## PARAMETERS

### -Document
Live PDF document.

```yaml
Type: PdfDocument
Parameter Sets: Document
Aliases: None
Possible values:

Required: True
Position: named
Default value: None
Accept pipeline input: True (ByValue)
Accept wildcard characters: False
```

### -IgnorePermissionRestrictions
Read a file whose permissions restrict content extraction.

```yaml
Type: SwitchParameter
Parameter Sets: Path, LiteralPath
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -LiteralPath
Literal PDF file, including FileInfo.FullName and provider PSPath.

```yaml
Type: String[]
Parameter Sets: LiteralPath
Aliases: PSPath, FullName
Possible values:

Required: True
Position: named
Default value: None
Accept pipeline input: True (ByPropertyName)
Accept wildcard characters: False
```

### -LoadOptions
Load options or a hashtable of their properties.

```yaml
Type: PdfLoadOptions
Parameter Sets: Path, LiteralPath
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Page
Pages to read, such as 1, 2-4 or 1,3. All pages by default.

```yaml
Type: OfficePageRange
Parameter Sets: Path, LiteralPath, Document
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Password
Password that opens an encrypted file.

```yaml
Type: SecureString
Parameter Sets: Path, LiteralPath
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Path
PDF file with FileSystem wildcard expansion.

```yaml
Type: String[]
Parameter Sets: Path
Aliases: None
Possible values:

Required: True
Position: 0
Default value: None
Accept pipeline input: False
Accept wildcard characters: True
```

### CommonParameters
This cmdlet supports the common parameters: -Debug, -ErrorAction, -ErrorVariable, -InformationAction, -InformationVariable, -OutVariable, -OutBuffer, -PipelineVariable, -Verbose, -WarningAction, and -WarningVariable. For more information, see [about_CommonParameters](http://go.microsoft.com/fwlink/?LinkID=113216).

## INPUTS

- `System.String[]`
- `OfficeIMO.Pdf.PdfDocument`

## OUTPUTS

- `OfficeIMO.Pdf.PdfExtractedImage`

## RELATED LINKS

- None
