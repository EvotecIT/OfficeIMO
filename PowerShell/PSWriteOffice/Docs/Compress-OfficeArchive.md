---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Compress-OfficeArchive
## SYNOPSIS
Creates an archive from files and folders.

## SYNTAX
### __AllParameterSets
```powershell
Compress-OfficeArchive [-Path] <string[]> [-DestinationPath] <string> [-Format <ArchiveFormat>] [-CompressionLevel <ArchiveCompressionLevel>] [-PreserveFileTimes] [-WhatIf] [-Confirm] [<CommonParameters>]
```

## DESCRIPTION
A file is stored under its name and a folder under its own name, with everything beneath it. The format follows the
destination's extension (.zip, .7z, .tar, .tar.gz, .tgz, .tar.zst, .tar.xz, .tar.bz2, .tar.lz4, .tar.lz, .cpio, .a,
.iso or .cab) unless -Format names one. The archive is written beside the destination and published only when complete,
and an existing destination is never replaced.

## EXAMPLES

### EXAMPLE 1
```powershell
Compress-OfficeArchive -Path ./reports, ./summary.xlsx -DestinationPath ./reports.tar.gz
```


### EXAMPLE 2
```powershell
Get-ChildItem ./logs -Filter *.log | Compress-OfficeArchive -DestinationPath ./logs.7z -CompressionLevel Smallest
```


## PARAMETERS

### -CompressionLevel
Encoder effort.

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

### -DestinationPath
The archive to create. It must not exist.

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

### -Format
The archive format, such as Zip, TarGZip or SevenZip. Defaults to the one the destination's extension names.

```yaml
Type: ArchiveFormat
Parameter Sets: __AllParameterSets
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Path
Literal paths of files and folders to archive. Binds from FullName and PSPath on pipeline input.

```yaml
Type: String[]
Parameter Sets: __AllParameterSets
Aliases: FullName, PSPath, LiteralPath
Possible values:

Required: True
Position: 0
Default value: None
Accept pipeline input: True (ByValue, ByPropertyName)
Accept wildcard characters: False
```

### -PreserveFileTimes
Records each file's last write time. Off by default so the same files always give the same archive bytes.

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

### CommonParameters
This cmdlet supports the common parameters: -Debug, -ErrorAction, -ErrorVariable, -InformationAction, -InformationVariable, -OutVariable, -OutBuffer, -PipelineVariable, -Verbose, -WarningAction, and -WarningVariable. For more information, see [about_CommonParameters](http://go.microsoft.com/fwlink/?LinkID=113216).

## INPUTS

- `System.String[]`

## OUTPUTS

- `System.IO.FileInfo`

## RELATED LINKS

- None
