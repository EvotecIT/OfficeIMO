---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Get-OfficePdfFont
## SYNOPSIS
Lists fonts with embedding and ToUnicode diagnostics.

## SYNTAX
### Path (Default)
```powershell
Get-OfficePdfFont [-Path] <string[]> [-Subtype <string>] [-NeedsReview] [-Password <securestring>] [-IgnorePermissionRestrictions] [-LoadOptions <PdfLoadOptions>] [<CommonParameters>]
```

### LiteralPath
```powershell
Get-OfficePdfFont -LiteralPath <string[]> [-Subtype <string>] [-NeedsReview] [-Password <securestring>] [-IgnorePermissionRestrictions] [-LoadOptions <PdfLoadOptions>] [<CommonParameters>]
```

### Document
```powershell
Get-OfficePdfFont -Document <PdfDocument> [-Subtype <string>] [-NeedsReview] [<CommonParameters>]
```

## DESCRIPTION
Lists fonts with embedding and ToUnicode diagnostics.

## EXAMPLES

### EXAMPLE 1
```powershell
Get-OfficePdfFont -Path .\Report.pdf
```

Shows each font with its embedding and ToUnicode status.

### EXAMPLE 2
```powershell
Get-ChildItem -Path .\Archive -Filter '*.pdf' | ForEach-Object {
                $file = $_
                Get-OfficePdfFont -LiteralPath $file.FullName -NeedsReview |
                    Select-Object @{ Name = 'File'; Expression = { $file.Name } }, BaseFont, HasToUnicodeMap, HasEmbeddedFontFile
            }
```

Checks a folder for fonts that need review, such as missing ToUnicode maps, before indexing the files for search.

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
After authentication, explicitly ignore owner-imposed usage restrictions.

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
Literal PDF paths, including FileInfo.FullName and provider PSPath.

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
Native source parsing, authentication and resource settings.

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

### -NeedsReview
Return only fonts that need review: fonts without an embedded font file, except the standard 14 Type1 fonts, and Type0 or Identity-encoded fonts without a ToUnicode map.

```yaml
Type: SwitchParameter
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
Source password as a SecureString, credential, or warned plaintext value.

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
PDF paths with FileSystem wildcard expansion.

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

### -Subtype
Return only fonts of this subtype, such as Type0 or TrueType.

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

### CommonParameters
This cmdlet supports the common parameters: -Debug, -ErrorAction, -ErrorVariable, -InformationAction, -InformationVariable, -OutVariable, -OutBuffer, -PipelineVariable, -Verbose, -WarningAction, and -WarningVariable. For more information, see [about_CommonParameters](http://go.microsoft.com/fwlink/?LinkID=113216).

## INPUTS

- `System.String[]`
- `OfficeIMO.Pdf.PdfDocument`

## OUTPUTS

- `OfficeIMO.Pdf.PdfFontDiagnostic`

## RELATED LINKS

- None
