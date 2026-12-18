---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Get-OfficeArchiveEntry
## SYNOPSIS
Lists the members of an archive.

## SYNTAX
### Path (Default)
```powershell
Get-OfficeArchiveEntry [-Path] <string> [[-Entry] <string[]>] [-AdditionalVolume <string[]>] [-Kind <ArchiveEntryKind[]>] [-Options <ArchiveReaderOptions>] [<CommonParameters>]
```

### LiteralPath
```powershell
Get-OfficeArchiveEntry [[-Entry] <string[]>] -LiteralPath <string> [-AdditionalVolume <string[]>] [-Kind <ArchiveEntryKind[]>] [-Options <ArchiveReaderOptions>] [<CommonParameters>]
```

## DESCRIPTION
Members are returned in stored order without extracting anything. Path is the portable member path with forward
slashes; directory paths end in a slash. Supply additional volumes in their original order.

## EXAMPLES

### EXAMPLE 1
```powershell
Get-OfficeArchiveEntry -Path ./reports.tar.gz -Entry '*.pdf'
```


### EXAMPLE 2
```powershell
Get-OfficeArchiveEntry -Path ./reports.tar.gz -Entry '*.pdf' -Kind File
```

Filter members by path pattern and kind.

## PARAMETERS

### -AdditionalVolume
Additional volume paths in archive order.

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
Member path patterns with wildcards, matched case-insensitively against the path without a directory's trailing slash.

```yaml
Type: String[]
Parameter Sets: Path, LiteralPath
Aliases: None
Possible values:

Required: False
Position: 1
Default value: None
Accept pipeline input: False
Accept wildcard characters: True
```

### -Kind
Returns only members of these kinds.

```yaml
Type: ArchiveEntryKind[]
Parameter Sets: Path, LiteralPath
Aliases: None
Possible values: File, Directory, SymbolicLink, HardLink, Special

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
Finite inspection limits and an optional password.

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

### -Path
Path to the archive or its first volume, with FileSystem wildcard expansion. Each matching archive is listed.

```yaml
Type: String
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

- `System.IO.FileInfo`: A file from Get-Item supplies FullName to LiteralPath.

## OUTPUTS

- `OfficeIMO.Archives.ArchiveEntry`

## RELATED LINKS

- None
