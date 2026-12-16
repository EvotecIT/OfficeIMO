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
### __AllParameterSets
```powershell
Rename-OfficeArchiveEntry [-LiteralPath] <string> [-Entry] <string> [-NewName] <string> [-CompressionLevel <ArchiveCompressionLevel>] [-Options <ArchiveReaderOptions>] [-WhatIf] [-Confirm] [<CommonParameters>]
```

## DESCRIPTION
ZIP members keep their compressed bytes. Renaming a directory record leaves the names beneath it unchanged. The
archive is replaced only when the new one is complete.

## EXAMPLES

### EXAMPLE 1
```powershell
Rename-OfficeArchiveEntry -LiteralPath ./site.zip -Entry 'readme.txt' -NewName 'README.md'
```


### EXAMPLE 2
```powershell
PS> Rename-OfficeArchiveEntry -LiteralPath ./site.7z -Entry 'logo.png' -NewName 'images/logo.png'
```

Renaming can change the member's folder.

## PARAMETERS

### -CompressionLevel
Encoder effort for rewritten content.

```yaml
Type: ArchiveCompressionLevel
Parameter Sets: __AllParameterSets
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
Parameter Sets: __AllParameterSets
Aliases: None
Possible values:

Required: True
Position: 1
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -LiteralPath
Literal path to the ZIP, TAR or 7z archive to change.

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

### -NewName
The member's new path with forward slashes.

```yaml
Type: String
Parameter Sets: __AllParameterSets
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
Parameter Sets: __AllParameterSets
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

- `System.String`

## OUTPUTS

- `System.Void`

## RELATED LINKS

- None
