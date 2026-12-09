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
### __AllParameterSets
```powershell
Expand-OfficeArchive [-LiteralPath] <string> -Destination <string> [-AdditionalVolume <string[]>] [-Entry <string[]>] [-Overwrite <ArchiveExtractionOverwrite>] [-Options <ArchiveExtractionOptions>] [-WhatIf] [-Confirm] [<CommonParameters>]
```

## DESCRIPTION
The archive engine verifies the selected content before publishing the directory. Use -WhatIf to preview
publication or -Confirm to request confirmation before extraction. Select members by their portable relative names.
The result's Files collection lists the files that were published.

## EXAMPLES

### EXAMPLE 1
```powershell
Expand-OfficeArchive -LiteralPath ./documents.zip -Destination ./unpacked -Entry 'one.txt','notes/two.txt'
```


### EXAMPLE 2
```powershell
Expand-OfficeArchive -LiteralPath ./update.tar.gz -Destination ./site -Overwrite OverwriteIfNewer
```


### EXAMPLE 3
```powershell
Expand-OfficeArchive -LiteralPath ./documents.z01 -AdditionalVolume ./documents.z02,./documents.zip -Destination ./unpacked -Entry 'report.pdf'
```


## PARAMETERS

### -AdditionalVolume
Additional volume paths in archive order. The format is detected from the first volume.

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

### -Destination
Path to the destination directory. Unless -Overwrite says otherwise, it must not exist or be empty.

```yaml
Type: String
Parameter Sets: __AllParameterSets
Aliases: None
Possible values:

Required: True
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Entry
One or more portable relative file paths. Use forward slashes even on Windows, for example reports/monthly.csv.
Matching is exact and case-sensitive. Names with no match are skipped. The extractor validates every discovered member
path before applying this filter, including unselected members. When Options also selects files, both filters must match.
Extraction fails when a selected member has an unsupported type. To skip TAR symbolic links with valid member names,
list the regular files explicitly.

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
Literal path to the archive or its first volume.

```yaml
Type: String
Parameter Sets: __AllParameterSets
Aliases: None
Possible values:

Required: True
Position: 0
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Options
Finite extraction limits, an optional password, and opt-in passive prefix limits.

```yaml
Type: ArchiveExtractionOptions
Parameter Sets: __AllParameterSets
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Overwrite
What to do when the destination already holds files: Fail (the default) requires an absent or empty folder;
Skip, Overwrite and OverwriteIfNewer merge into it, deciding per file. The result's SkippedFiles lists the files kept.

```yaml
Type: ArchiveExtractionOverwrite
Parameter Sets: __AllParameterSets
Aliases: None
Possible values: Fail, Skip, Overwrite, OverwriteIfNewer

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### CommonParameters
This cmdlet supports the common parameters: -Debug, -ErrorAction, -ErrorVariable, -InformationAction, -InformationVariable, -OutVariable, -OutBuffer, -PipelineVariable, -Verbose, -WarningAction, and -WarningVariable. For more information, see [about_CommonParameters](http://go.microsoft.com/fwlink/?LinkID=113216).

## INPUTS

- `None`

## OUTPUTS

- `OfficeIMO.Archives.ArchiveExtractionResult`

## RELATED LINKS

- None
