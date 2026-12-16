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
Save-OfficeEpub [[-Path] <string>] -Document <EpubPublication> [-SaveOptions <EpubSaveOptions>] [-AllowLoss] [-RemoveInvalidatedSignatures] [-MaxOutputBytes <Int64>] [-ReaderProfile <EpubReaderProfile>] [-GrayscaleImages] [-ReportVariable <string>] [-PassThru] [-NoClobber] [-WhatIf] [-Confirm] [<CommonParameters>]
```

## DESCRIPTION
Save replaces its destination after validation. ReportVariable keeps the native write report.

Use -WhatIf to preview writing the EPUB or -Confirm to prompt before writing.

## EXAMPLES

### EXAMPLE 1
```powershell
$book | Save-OfficeEpub -ReportVariable report
            $report.Diagnostics
```


### EXAMPLE 2
```powershell
PS> $book = Open-OfficeEpub -Path .\Library\Policies.epub
Set-OfficeEpubDocumentProperty -Document $book -Title 'Policies 2026'
Save-OfficeEpub -Document $book -Path .\Library\Policies-2026.epub -RemoveInvalidatedSignatures -PassThru
```

Removes signatures that the edit invalidated and returns the write report.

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
Maximum compressed output size. Defaults to 128 MiB.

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

### -NoClobber
Refuse to replace an existing file. Without it the save replaces the file.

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

### -PassThru
Return the saved file as a FileInfo. The command writes nothing to the pipeline without this switch.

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

### -ReportVariable
Name of a variable that receives the save report, without the dollar sign. It is set in the scope that calls the command and
holds the report itself for one document, or an array in pipeline order for several. A save refused because it would lose
content also stores its report, and a save that fails for another reason sets it to $null. Nothing is stored with -WhatIf.

```yaml
Type: String
Parameter Sets: Document
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -SaveOptions
Save options, or a hashtable of their properties. Parameters given explicitly override them.

```yaml
Type: EpubSaveOptions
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

- `System.IO.FileInfo`

## RELATED LINKS

- None
