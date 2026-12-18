---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Get-OfficePdfInteractionMap
## SYNOPSIS
Builds text-selection and interactive hit regions for one page.

## SYNTAX
### Path (Default)
```powershell
Get-OfficePdfInteractionMap [-Path] <string[]> [-Page <int>] [-Options <Object[]>] [-Password <securestring>] [-IgnorePermissionRestrictions] [-LoadOptions <PdfLoadOptions>] [<CommonParameters>]
```

### LiteralPath
```powershell
Get-OfficePdfInteractionMap -LiteralPath <string[]> [-Page <int>] [-Options <Object[]>] [-Password <securestring>] [-IgnorePermissionRestrictions] [-LoadOptions <PdfLoadOptions>] [<CommonParameters>]
```

### Document
```powershell
Get-OfficePdfInteractionMap -Document <PdfDocument> [-Page <int>] [-Options <Object[]>] [<CommonParameters>]
```

## DESCRIPTION
Builds text-selection and interactive hit regions for one page.

## EXAMPLES

### EXAMPLE 1
```powershell
Get-OfficePdfInteractionMap -Path .\Report.pdf -Page 1
```

Returns text-selection and link hit regions for page 1.

### EXAMPLE 2
```powershell
$pdf = Open-OfficePdf -Path .\Manuals\Installation-Guide.pdf
$pageCount = (Get-OfficeDocumentInfo -Document $pdf).PageCount
$maps = foreach ($page in 1..$pageCount) {
    Get-OfficePdfInteractionMap -Document $pdf -Page $page
}
Close-OfficePdf -Document $pdf
$maps | ConvertTo-Json -Depth 6 | Set-Content -Path .\Manuals\Installation-Guide.map.json
```

Builds the hit regions for every page of a live document so a custom viewer can highlight links and form widgets.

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

### -Options
Interaction map settings, as option objects or hashtables.

```yaml
Type: Object[]
Parameter Sets: Path, LiteralPath, Document
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Page
One-based page to map.

```yaml
Type: Int32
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

### CommonParameters
This cmdlet supports the common parameters: -Debug, -ErrorAction, -ErrorVariable, -InformationAction, -InformationVariable, -OutVariable, -OutBuffer, -PipelineVariable, -Verbose, -WarningAction, and -WarningVariable. For more information, see [about_CommonParameters](http://go.microsoft.com/fwlink/?LinkID=113216).

## INPUTS

- `System.String[]`
- `OfficeIMO.Pdf.PdfDocument`

## OUTPUTS

- `OfficeIMO.Pdf.PdfPageInteractionMap`

## RELATED LINKS

- None
