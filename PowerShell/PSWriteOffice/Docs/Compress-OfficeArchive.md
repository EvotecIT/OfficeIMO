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
### Path (Default)
```powershell
Compress-OfficeArchive [-Path] <string[]> -OutputPath <string> [-NoClobber] [-Format <ArchiveFormat>] [-CabCompression <ArchiveCompression>] [-CompressionLevel <ArchiveCompressionLevel>] [-PartSize <int>] [-ThrottleLimit <int>] [-PreserveFileTimes] [-PreserveUnixPermissions] [-StoreSymbolicLinks] [-VolumeSize <long>] [-WhatIf] [-Confirm] [<CommonParameters>]
```

### LiteralPath
```powershell
Compress-OfficeArchive -LiteralPath <string[]> -OutputPath <string> [-NoClobber] [-Format <ArchiveFormat>] [-CabCompression <ArchiveCompression>] [-CompressionLevel <ArchiveCompressionLevel>] [-PartSize <int>] [-ThrottleLimit <int>] [-PreserveFileTimes] [-PreserveUnixPermissions] [-StoreSymbolicLinks] [-VolumeSize <long>] [-WhatIf] [-Confirm] [<CommonParameters>]
```

## DESCRIPTION
A file is stored under its name and a folder under its own name, with everything beneath it. The format follows the
destination's extension (.zip, .7z, .tar, .tar.gz, .tgz, .tar.zst, .tar.xz, .tar.bz2, .tar.lz4, .tar.lz, .cpio, .a,
.iso or .cab) unless -Format names one. The archive is written beside the destination and published only when complete.
An existing destination is replaced unless -NoClobber is given. Split output (-VolumeSize) needs unused destination paths.

## EXAMPLES

### EXAMPLE 1
```powershell
Compress-OfficeArchive -Path ./reports, ./summary.xlsx -OutputPath ./reports.tar.gz
```


### EXAMPLE 2
```powershell
Compress-OfficeArchive -Path ./reports -OutputPath ./reports.cab -CabCompression Lzx
            Expand-OfficeArchive -Path ./reports.cab -OutputDirectory ./restored
```


### EXAMPLE 3
```powershell
Compress-OfficeArchive -Path ./publish -OutputPath ./publish.zip -VolumeSize 100MB
```


### EXAMPLE 4
```powershell
Compress-OfficeArchive -Path ./publish -OutputPath ./publish.tar.gz -PreserveUnixPermissions -StoreSymbolicLinks
```


### EXAMPLE 5
```powershell
Get-ChildItem ./logs -Filter *.log | Compress-OfficeArchive -OutputPath ./logs.7z -CompressionLevel Smallest
```


### EXAMPLE 6
```powershell
Compress-OfficeArchive -Path ./data -OutputPath ./data.tar.zst -PartSize 16MB -ThrottleLimit 8
```


## PARAMETERS

### -CabCompression
Compression for CAB files only. MsZip is the default. Lzx uses a 32 KiB window.

```yaml
Type: ArchiveCompression
Parameter Sets: Path, LiteralPath
Aliases: None
Possible values: MsZip, Lzx

Required: False
Position: named
Default value: MsZip
Accept pipeline input: False
Accept wildcard characters: False
```

### -CompressionLevel
Encoder effort. For CAB this applies only to MsZip.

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
The archive format, such as Zip, TarGZip or SevenZip. Defaults to the one the destination's extension names.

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
Literal paths of files and folders to archive. Binds from FullName and PSPath on pipeline input.

```yaml
Type: String[]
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
Refuse to replace an existing archive. Without it a single-file archive replaces the file; split volumes always need unused paths.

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

### -OutputPath
The archive to create.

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

### -PartSize
For .tar.xz and .tar.zst: encodes the data in independent parts of this many bytes, from 64 KB to 1 GB, so -ThrottleLimit
threads can encode them at once. The output depends only on the input, the level and this size, never on
-ThrottleLimit. Without it the data is encoded as one part on one thread.

```yaml
Type: Int32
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
Files and folders to archive, with FileSystem wildcard expansion.

```yaml
Type: String[]
Parameter Sets: Path
Aliases: None
Possible values:

Required: True
Position: 0
Default value: None
Accept pipeline input: True (ByValue)
Accept wildcard characters: True
```

### -PreserveFileTimes
Records each file's last write time. Off by default so the same files always give the same archive bytes.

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

### -PreserveUnixPermissions
Records each file's and folder's Unix permission bits on Linux and macOS. Off by default, which writes rw-r--r--
files and rwxr-xr-x folders.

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

### -StoreSymbolicLinks
Stores symbolic links inside archived folders as links, without following them. Off by default, which refuses
folders that contain symbolic links. Needs PowerShell 7; Windows PowerShell 5.1 refuses it.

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

### -ThrottleLimit
How many parts -PartSize gives are encoded at once. Defaults to 1. It never changes the output.

```yaml
Type: Int32
Parameter Sets: Path, LiteralPath
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -VolumeSize
Splits the archive into volumes of at most this many bytes, 64 KB or more. A ZIP becomes a split ZIP whose last
volume is the destination (name.z01, name.z02, ..., name.zip); other formats become numbered slices (name.001,
name.002, ...). Every volume is returned.

```yaml
Type: Int64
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

- `System.String[]`

## OUTPUTS

- `System.IO.FileInfo`

## RELATED LINKS

- None
