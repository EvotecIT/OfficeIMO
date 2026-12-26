---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Expand-OfficeArchive
## SYNOPSIS
Extracts verified archive members to a directory.

## SYNTAX
### Path (Default)
```powershell
Expand-OfficeArchive [-Path] <string> -OutputDirectory <string> [-AdditionalVolume <string[]>] [-Entry <string[]>] [-Options <ArchiveExtractionOptions>] [-WhatIf] [-Confirm] [<CommonParameters>]
```

### LiteralPath
```powershell
Expand-OfficeArchive -LiteralPath <string> -OutputDirectory <string> [-AdditionalVolume <string[]>] [-Entry <string[]>] [-Options <ArchiveExtractionOptions>] [-WhatIf] [-Confirm] [<CommonParameters>]
```

## DESCRIPTION
The archive engine verifies the selected content before publishing the directory. Use -WhatIf to preview
publication or -Confirm to request confirmation before extraction. Select members by their portable relative names.
The result's Files collection lists the files that were published.

## EXAMPLES

### EXAMPLE 1
```powershell
Expand-OfficeArchive -Path ./documents.zip -OutputDirectory ./unpacked -Entry 'one.txt','notes/two.txt'
```


### EXAMPLE 2
```powershell
Expand-OfficeArchive -Path ./update.tar.gz -OutputDirectory ./site -Options @{ FileConflict = 'OverwriteIfNewer' }
```


### EXAMPLE 3
```powershell
(Expand-OfficeArchive -Path ./linux.tar.gz -OutputDirectory ./unpacked -Options @{ UnsupportedMembers = 'Rename' }).AdjustedMembers
```


### EXAMPLE 4
```powershell
Expand-OfficeArchive -Path ./documents.z01 -AdditionalVolume ./documents.z02,./documents.zip -OutputDirectory ./unpacked -Entry 'report.pdf'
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

### -Entry
One or more portable relative file paths. Use forward slashes even on Windows, for example reports/monthly.csv.
Matching is exact and case-sensitive. Names with no match are skipped. The extractor checks every discovered member
path before applying this filter, including unselected members. Unsafe paths, such as absolute ones or ones with .., always
fail. Clashing and unsupported names of unselected members are ignored when UnsupportedMembers in Options is Skip or Rename, except in MSI
packages, which always use Fail. When Options also selects files, both filters must match.
Extraction fails when a selected member has an unsupported type. To skip TAR symbolic links with valid member names,
list the regular files explicitly.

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
Finite extraction limits, an optional password, opt-in passive prefix limits, and FileConflict: Fail (the default)
requires an absent or empty folder; Skip, Overwrite and OverwriteIfNewer merge into it, deciding per file. The result's
SkippedFiles lists the files kept. UnsupportedMembers decides about repeated names, names the platform does not allow and
device records: Fail (the default), Skip or Rename. The result's AdjustedMembers lists them. MSI packages always use Fail.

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

### -OutputDirectory
The folder to extract into. Unless the options' FileConflict says otherwise, it must not exist or be empty.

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
Path to the archive or its first volume, with FileSystem wildcard expansion. It must match one file.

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

- `OfficeIMO.Archives.ArchiveExtractionResult`

## RELATED LINKS

- None
