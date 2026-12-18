---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Repair-OfficeArchive
## SYNOPSIS
Recovers the members of a damaged archive that pass their format's checks into a new archive.

## SYNTAX
### Path (Default)
```powershell
Repair-OfficeArchive [-Path] <string> -OutputPath <string> [-Format <ArchiveFormat>] [-NoClobber] [-CompressionLevel <ArchiveCompressionLevel>] [-Options <ArchiveExtractionOptions>] [-WhatIf] [-Confirm] [<CommonParameters>]
```

### LiteralPath
```powershell
Repair-OfficeArchive -LiteralPath <string> -OutputPath <string> [-Format <ArchiveFormat>] [-NoClobber] [-CompressionLevel <ArchiveCompressionLevel>] [-Options <ArchiveExtractionOptions>] [-WhatIf] [-Confirm] [<CommonParameters>]
```

## DESCRIPTION
ZIP and TAR archives are scanned for member headers, so they recover without a central directory and past a
damaged member; a compressed TAR is decoded as far as its stream allows. 7z, RAR, CAB, MSI, ar, cpio and ISO archives
are read through their own directory, keeping every member that verifies. ZIP is rewritten as ZIP, TAR as TAR and the
other formats as ZIP. The new archive is published only when complete. The returned report lists the recovered
members and every skipped range or member with its reason; adjacent rejected TAR members share one range, whose reason
describes the first problem found in it. Recovery keeps what passes the checks its format allows: TAR stores no
content checksum, so a TAR member with a valid header and a complete but corrupted body is kept. A compressed TAR
whose stream is truncated or fails its own checksum still yields members, with the failure in DecodingError and only
Structure in their IntegrityChecks. Check DecodingError as well as each member's IntegrityChecks.

## EXAMPLES

### EXAMPLE 1
```powershell
Repair-OfficeArchive -Path ./download.zip -OutputPath ./recovered.zip
```


### EXAMPLE 2
```powershell
$report = Repair-OfficeArchive -Path ./backup.tar.gz -OutputPath ./backup-recovered.tar.gz
$report.SkippedRanges | Format-Table Offset, Length, Reason
```


## PARAMETERS

### -CompressionLevel
Encoder effort for the recovered archive.

```yaml
Type: ArchiveCompressionLevel
Parameter Sets: Path, LiteralPath
Aliases: None
Possible values: Default, Fastest, Fast, Best, Smallest

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Format
The damaged archive's format, when its start is too damaged to detect, for example Zip or TarGZip.

```yaml
Type: ArchiveFormat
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
Literal path to the damaged archive. Binds from the pipeline by property name, including FullName and PSPath.

```yaml
Type: String
Parameter Sets: LiteralPath
Aliases: FullName, PSPath
Possible values:

Required: True
Position: named
Default value: None
Accept pipeline input: True (ByPropertyName)
Accept wildcard characters: False
```

### -NoClobber
Fails instead of replacing an existing output file.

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

### -Options
Finite input, entry and expansion limits, the ZIP legacy code page and an optional password.

```yaml
Type: ArchiveExtractionOptions
Parameter Sets: Path, LiteralPath
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -OutputPath
The recovered archive to create, in the format the report's OutputFormat names. An existing file is replaced unless -NoClobber is given.

```yaml
Type: String
Parameter Sets: Path, LiteralPath
Aliases: None
Possible values:

Required: True
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Path
Path to the damaged archive, with FileSystem wildcard expansion. It must match one file.

```yaml
Type: String
Parameter Sets: Path
Aliases: None
Possible values:

Required: True
Position: 0
Default value: None
Accept pipeline input: True (ByValue)
Accept wildcard characters: True
```

### CommonParameters
This cmdlet supports the common parameters: -Debug, -ErrorAction, -ErrorVariable, -InformationAction, -InformationVariable, -OutVariable, -OutBuffer, -PipelineVariable, -Verbose, -WarningAction, and -WarningVariable. For more information, see [about_CommonParameters](http://go.microsoft.com/fwlink/?LinkID=113216).

## INPUTS

- `None`

## OUTPUTS

- `OfficeIMO.Archives.ArchiveRecoveryResult`

## RELATED LINKS

- None
