---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Rename-OfficeArchiveEntry
## SYNOPSIS
Renames one member of a ZIP, TAR or 7z archive.

## SYNTAX
### Path (Default)
```powershell
Rename-OfficeArchiveEntry [-Path] <string> [-Entry] <string> [-NewName] <string> [-CompressionLevel <ArchiveCompressionLevel>] [-Options <ArchiveReaderOptions>] [-WhatIf] [-Confirm] [<CommonParameters>]
```

### LiteralPath
```powershell
Rename-OfficeArchiveEntry [-Entry] <string> [-NewName] <string> -LiteralPath <string> [-CompressionLevel <ArchiveCompressionLevel>] [-Options <ArchiveReaderOptions>] [-WhatIf] [-Confirm] [<CommonParameters>]
```

## DESCRIPTION
ZIP members keep their compressed bytes. Renaming a directory record leaves the names beneath it unchanged. The
archive is replaced only when the new one is complete.

## EXAMPLES

### EXAMPLE 1
```powershell
Rename-OfficeArchiveEntry -Path ./site.zip -Entry 'readme.txt' -NewName 'README.md'
```


### EXAMPLE 2
```powershell
Rename-OfficeArchiveEntry -Path ./site.7z -Entry 'logo.png' -NewName 'images/logo.png'
```

Renaming can change the member's folder.

## PARAMETERS

### -CompressionLevel
Encoder effort for rewritten content.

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

### -Entry
The member's current path with forward slashes.

```yaml
Type: String
Parameter Sets: Path, LiteralPath
Aliases: None
Possible values:

Required: True
Position: 1
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -LiteralPath
Literal path to the ZIP, TAR or 7z archive to change. Binds from the pipeline by property name, including FullName and PSPath.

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

### -NewName
The member's new path with forward slashes.

```yaml
Type: String
Parameter Sets: Path, LiteralPath
Aliases: None
Possible values:

Required: True
Position: 2
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Options
Finite limits and an optional password for reading the existing archive.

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
Path to the ZIP, TAR or 7z archive to change, with FileSystem wildcard expansion. Each matching archive is changed.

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

- `System.String`

## OUTPUTS

- `System.Void`

## RELATED LINKS

- None
