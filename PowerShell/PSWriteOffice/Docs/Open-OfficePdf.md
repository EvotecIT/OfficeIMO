---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Open-OfficePdf
## SYNOPSIS
Opens PDF documents, or edits each one in a content block and saves it back when the block ends.

## SYNTAX
### Path (Default)
```powershell
Open-OfficePdf [-Path] <string[]> [[-Content] <scriptblock>] [-PassThru] [-AllowLoss] [-Show] [-Password <securestring>] [-IgnorePermissionRestrictions] [-LoadOptions <PdfLoadOptions>] [-Untrusted] [-WhatIf] [-Confirm] [<CommonParameters>]
```

### LiteralPath
```powershell
Open-OfficePdf [[-Content] <scriptblock>] -LiteralPath <string[]> [-PassThru] [-AllowLoss] [-Show] [-Password <securestring>] [-IgnorePermissionRestrictions] [-LoadOptions <PdfLoadOptions>] [-Untrusted] [-WhatIf] [-Confirm] [<CommonParameters>]
```

## DESCRIPTION
Without a block the live documents are returned and nothing is written. With a block each input is saved in place, atomically; to keep
the original, copy it first or open it without a block and use Save-OfficePdf -Path. Opening preserves the existing theme and security settings.

## EXAMPLES

### EXAMPLE 1
```powershell
Get-Item -LiteralPath './Review[final].pdf' | Open-OfficePdf -PassThru {
                Remove-OfficePdfPage -Page last
                Set-OfficePdfDocumentProperty -Title 'Reviewed report'
            }
```


### EXAMPLE 2
```powershell
$documents = Open-OfficePdf -Path './Reports/*.pdf'
try { $documents | ForEach-Object { $_.Read().Text } }
finally { $documents | Close-OfficePdf }
```


### EXAMPLE 3
```powershell
$document = Open-OfficePdf -Path ./upload.pdf -Untrusted
$document = Set-OfficePdfDocumentProperty -Document $document -Title 'Checked upload' -PassThru
Save-OfficePdf -Document $document -Path ./checked.pdf
Close-OfficePdf -Document $document
```


## PARAMETERS

### -AllowLoss
Accept content the editing block's save reports as lost.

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

### -Content
An optional editing block; omission returns the live documents.

```yaml
Type: ScriptBlock
Parameter Sets: Path, LiteralPath
Aliases: None
Possible values:

Required: False
Position: 0
Default value: None
Accept pipeline input: False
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
Literal PDF files; accepts FileInfo.FullName and provider PSPath from the pipeline.

```yaml
Type: String[]
Parameter Sets: LiteralPath
Aliases: FullName, PSPath
Possible values:

Required: True
Position: named
Default value: None
Accept pipeline input: True (ByValue, ByPropertyName)
Accept wildcard characters: False
```

### -LoadOptions
Load options or a hashtable of their properties: parsing, resource limits and authentication.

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

### -PassThru
Return the saved file after a completed editing block.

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
One or more PDF files, with FileSystem wildcard expansion.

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

### -Show
Open the saved file after a completed editing block.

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

### -Untrusted
Use the engine's untrusted limits, for files from outside. Use -LoadOptions instead to set the limits yourself.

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

### CommonParameters
This cmdlet supports the common parameters: -Debug, -ErrorAction, -ErrorVariable, -InformationAction, -InformationVariable, -OutVariable, -OutBuffer, -PipelineVariable, -Verbose, -WarningAction, and -WarningVariable. For more information, see [about_CommonParameters](http://go.microsoft.com/fwlink/?LinkID=113216).

## INPUTS

- `System.String[]`

## OUTPUTS

- `OfficeIMO.Pdf.PdfDocument`
- `System.IO.FileInfo`

## RELATED LINKS

- None
