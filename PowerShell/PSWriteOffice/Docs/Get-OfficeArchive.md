---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Get-OfficeArchive
## SYNOPSIS
Summarizes an archive or runs the available integrity checks on its members.

## SYNTAX
### Path (Default)
```powershell
Get-OfficeArchive [-Path] <string> [-AdditionalVolume <string[]>] [-Verify] [-Ordinal <int[]>] [-Options <ArchiveReaderOptions>] [<CommonParameters>]
```

### LiteralPath
```powershell
Get-OfficeArchive -LiteralPath <string> [-AdditionalVolume <string[]>] [-Verify] [-Ordinal <int[]>] [-Options <ArchiveReaderOptions>] [<CommonParameters>]
```

## DESCRIPTION
The summary reports the detected format, volume count, input size and the number and total size of its members,
without extracting anything. Use Get-OfficeArchiveEntry to list the members. With -Verify, the result reports the checks
that passed and any unsupported or unreadable members. Supply additional volumes in their original order.

Pipe paths, FileInfo objects from Get-Item, or objects with a LiteralPath, FullName, or PSPath property to inspect their archives.

## EXAMPLES

### EXAMPLE 1
```powershell
Get-OfficeArchive -Path ./documents.zip
            Get-OfficeArchive -Path ./documents.zip -Verify -Ordinal 0
```


### EXAMPLE 2
```powershell
Get-OfficeArchive -Path ./documents.z01 -AdditionalVolume ./documents.z02,./documents.zip -Verify
```


## PARAMETERS

### -AdditionalVolume
Additional volume paths in archive order. The format is detected from the first volume.

```yaml
Type: String[]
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
Literal path to the archive or its first volume. Binds from the pipeline by property name, including FullName and PSPath.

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

### -Options
Finite inspection limits, an optional password, and opt-in passive prefix limits.

```yaml
Type: ArchiveReaderOptions
Parameter Sets: Path, LiteralPath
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
Path to the archive or its first volume, with FileSystem wildcard expansion. Each matching archive is summarized.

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

### -Verify
Read each selected readable payload in full and run the available integrity checks. Use -Ordinal to limit
the selection. Inspect IntegrityChecks on each result for the checks that passed. For a plain TAR, Status can be
Verified with only Structure checks.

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

- `System.String`: A path, with wildcards, binds to Path.
- `System.IO.FileInfo`: A file from Get-Item supplies FullName to LiteralPath.
- `System.Management.Automation.PSObject`: Supply a LiteralPath, FullName, or PSPath property.

## OUTPUTS

- `System.Management.Automation.PSObject`
- `OfficeIMO.Archives.ArchiveMemberVerification`

## RELATED LINKS

- None
