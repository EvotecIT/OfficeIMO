---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Get-OfficePdfAttachment
## SYNOPSIS
Lists the files embedded in a PDF. Use Export-OfficePdfAttachment to write them to files.

## SYNTAX
### Path (Default)
```powershell
Get-OfficePdfAttachment [-Path] <string[]> [-Password <securestring>] [-IgnorePermissionRestrictions] [-LoadOptions <PdfLoadOptions>] [-Name <string>] [<CommonParameters>]
```

### LiteralPath
```powershell
Get-OfficePdfAttachment -LiteralPath <string[]> [-Password <securestring>] [-IgnorePermissionRestrictions] [-LoadOptions <PdfLoadOptions>] [-Name <string>] [<CommonParameters>]
```

### Document
```powershell
Get-OfficePdfAttachment -Document <PdfDocument> [-Name <string>] [<CommonParameters>]
```

## DESCRIPTION
Lists embedded files, or extracts them with -OutputDirectory.

## EXAMPLES

### EXAMPLE 1
```powershell
Get-OfficePdfAttachment -Path ./invoice.pdf
```


### EXAMPLE 2
```powershell
PS> $pdf = Open-OfficePdf -Path .\Reports\Q3-Sales.pdf
try {
    Get-OfficePdfAttachment -Document $pdf | Select-Object -Property Name, Length
    Export-OfficePdfAttachment -Document $pdf -Name 'q3-sales.json' -OutputDirectory .\Extracted -NoClobber
} finally {
    Close-OfficePdf -Document $pdf
}
Get-Content -Path .\Extracted\q3-sales.json -Raw | ConvertFrom-Json
```

Lists the files embedded in the report, saves the named data file to a folder and loads it back as objects.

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

### -Name
Attachment name or file name to select. All attachments by default.

```yaml
Type: String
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

- `OfficeIMO.Pdf.PdfExtractedAttachment`

## RELATED LINKS

- None
