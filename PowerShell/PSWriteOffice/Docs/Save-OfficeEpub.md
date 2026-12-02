---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Save-OfficeEpub
## SYNOPSIS
Saves a native EPUB publication, rejecting loss unless explicitly allowed.

## SYNTAX
### Document (Default)
```powershell
Save-OfficeEpub [[-Path] <string>] -Document <EpubPublication> [-AllowLoss] [-RemoveInvalidatedSignatures] [-MaxOutputBytes <long>] [-ReaderProfile <EpubReaderProfile>] [-GrayscaleImages] [-PassThru] [-WhatIf] [-Confirm] [<CommonParameters>]
```

## DESCRIPTION
Save replaces its destination after validation. PassThru returns the native write report.

Use -WhatIf to preview writing the EPUB or -Confirm to prompt before writing.

## EXAMPLES

### EXAMPLE 1
```powershell
$report = $book | Save-OfficeEpub -PassThru
```


## PARAMETERS

### -AllowLoss
Permit reductions reported by the package writer.

```yaml
Type: SwitchParameter
Parameter Sets: Document
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Document
Live editable publication.

```yaml
Type: EpubPublication
Parameter Sets: Document
Aliases: None
Possible values:

Required: True
Position: named
Default value: None
Accept pipeline input: True (ByValue)
Accept wildcard characters: False
```

### -GrayscaleImages
Convert supported raster pixels to grayscale with an e-ink EPUB profile.

```yaml
Type: SwitchParameter
Parameter Sets: Document
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -MaxOutputBytes
Maximum compressed output size.

```yaml
Type: Int64
Parameter Sets: Document
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -PassThru
Return the native write report.

```yaml
Type: SwitchParameter
Parameter Sets: Document
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Path
Destination path; omission uses the native publication's associated path.

```yaml
Type: String
Parameter Sets: Document
Aliases: None
Possible values:

Required: False
Position: 0
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -ReaderProfile
Reader profile for EPUB output. Kobo requires a .kepub.epub path.

```yaml
Type: EpubReaderProfile
Parameter Sets: Document
Aliases: None
Possible values: Standard, Kobo, SendToKindle, EInkCompact, EInkLarge

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -RemoveInvalidatedSignatures
Explicitly remove signatures invalidated by edits. Reported loss still requires AllowLoss.

```yaml
Type: SwitchParameter
Parameter Sets: Document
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

- `OfficeIMO.Epub.EpubPublication`

## OUTPUTS

- `OfficeIMO.Epub.EpubWriteReport`

## RELATED LINKS

- None
