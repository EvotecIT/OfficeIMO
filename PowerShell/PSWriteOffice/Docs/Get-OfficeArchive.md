---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Get-OfficeArchive
## SYNOPSIS
Lists archive members or runs the available integrity checks on their payloads.

## SYNTAX
### __AllParameterSets
```powershell
Get-OfficeArchive [-LiteralPath] <string> [-AdditionalVolume <string[]>] [-VolumeFormat <ArchiveFormat>] [-Verify] [-Ordinal <int[]>] [-Options <ArchiveInspectionOptions>] [<CommonParameters>]
```

## DESCRIPTION
Inventory preserves source order and does not extract files. With -Verify, the result reports the checks that
passed and any unsupported or unreadable members. Supply additional volumes in their original order.

Pipe FileInfo objects from Get-Item or objects with a LiteralPath, FullName, or PSPath property to inspect their archives.

## EXAMPLES

### EXAMPLE 1
```powershell
Get-OfficeArchive -LiteralPath ./documents.zip
            Get-OfficeArchive -LiteralPath ./documents.zip -Verify -Ordinal 0
```


### EXAMPLE 2
```powershell
Get-OfficeArchive -LiteralPath ./documents.z01 -AdditionalVolume ./documents.z02,./documents.zip -VolumeFormat Zip -Verify
```


## PARAMETERS

### -AdditionalVolume
Additional volume paths in archive order. Multiple paths default to RAR5 when VolumeFormat is omitted.

```yaml
Type: String[]
Parameter Sets: __AllParameterSets
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -LiteralPath
Literal path to the archive or its first volume. Binds from the pipeline by property name, including FullName and PSPath.

```yaml
Type: String
Parameter Sets: __AllParameterSets
Aliases: FullName, PSPath
Possible values:

Required: True
Position: 0
Default value: None
Accept pipeline input: True (ByPropertyName)
Accept wildcard characters: False
```

### -Options
Finite inspection limits, optional ZIP and 7z passwords, and opt-in passive prefix limits.

```yaml
Type: ArchiveInspectionOptions
Parameter Sets: __AllParameterSets
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Ordinal
Distinct source ordinals from zero through the inventory count minus one, in requested order. Requires -Verify. Omit to verify every member. A repeated or out-of-range ordinal rejects the entire selection.

```yaml
Type: Int32[]
Parameter Sets: __AllParameterSets
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Verify
Read each selected readable payload in full and run the available integrity checks. Use -Ordinal to limit
the selection. Inspect IntegrityChecks on each result for the checks that passed. For a plain TAR, Status can be
Verified with only Structure checks.

```yaml
Type: SwitchParameter
Parameter Sets: __AllParameterSets
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -VolumeFormat
Container format for explicitly supplied volumes. Omit for automatic detection of a single archive.

```yaml
Type: ArchiveFormat
Parameter Sets: __AllParameterSets
Aliases: None
Possible values: Zip, SevenZip, Cab, RarLegacy, Rar5

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### CommonParameters
This cmdlet supports the common parameters: -Debug, -ErrorAction, -ErrorVariable, -InformationAction, -InformationVariable, -OutVariable, -OutBuffer, -PipelineVariable, -Verbose, -WarningAction, and -WarningVariable. For more information, see [about_CommonParameters](http://go.microsoft.com/fwlink/?LinkID=113216).

## INPUTS

- `System.IO.FileInfo`: A file from Get-Item supplies FullName to LiteralPath.
- `System.Management.Automation.PSObject`: Supply a LiteralPath, FullName, or PSPath property.

## OUTPUTS

- `OfficeIMO.Archives.ArchiveInspectionEntry`
- `OfficeIMO.Archives.ArchiveMemberVerification`

## RELATED LINKS

- None
