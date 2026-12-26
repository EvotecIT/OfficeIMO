---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# ConvertTo-OfficeCompressedData
## SYNOPSIS
Compresses a string, byte array or file into one gzip, Zstandard, xz, bzip2, LZ4, lzip or Brotli stream.

## SYNTAX
### Data (Default)
```powershell
ConvertTo-OfficeCompressedData [-InputObject] <Object> [-Method <ArchiveCompression>] [-CompressionLevel <ArchiveCompressionLevel>] [-PartSize <int>] [-ThrottleLimit <int>] [-SeekTable] [-ZstandardDictionary <ZstandardDictionary>] [-Encoding <Encoding>] [-WhatIf] [-Confirm] [<CommonParameters>]
```

### File
```powershell
ConvertTo-OfficeCompressedData -LiteralPath <string> -OutputPath <string> [-NoClobber] [-Method <ArchiveCompression>] [-CompressionLevel <ArchiveCompressionLevel>] [-PartSize <int>] [-ThrottleLimit <int>] [-SeekTable] [-ZstandardDictionary <ZstandardDictionary>] [-WhatIf] [-Confirm] [<CommonParameters>]
```

## DESCRIPTION
Strings are encoded as UTF-8 unless -Encoding names another encoding. With -LiteralPath, the file is compressed into
-OutputPath, which is published only when complete.

## EXAMPLES

### EXAMPLE 1
```powershell
$bytes = ConvertTo-OfficeCompressedData -InputObject 'hello' -Method GZip
ConvertTo-OfficeCompressedData -LiteralPath ./data.json -OutputPath ./data.json.zst -Method Zstandard
```


### EXAMPLE 2
```powershell
$dictionary = New-OfficeZstandardDictionary -Path ./samples/*.json
$bytes = ConvertTo-OfficeCompressedData -InputObject $json -Method Zstandard -ZstandardDictionary $dictionary
```


### EXAMPLE 3
```powershell
ConvertTo-OfficeCompressedData -LiteralPath ./dump.sql -OutputPath ./dump.sql.xz -Method Xz -PartSize 16MB -ThrottleLimit 8
```


### EXAMPLE 4
```powershell
ConvertTo-OfficeCompressedData -LiteralPath ./app.log -OutputPath ./app.log.zst -Method Zstandard -PartSize 1MB -SeekTable
```


## PARAMETERS

### -CompressionLevel
Encoder effort.

```yaml
Type: ArchiveCompressionLevel
Parameter Sets: Data, File
Aliases: None
Possible values: Default, Fastest, Fast, Best, Smallest

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Encoding
Text encoding for a string: a name such as utf8 or unicode, a code page number or an Encoding object. Defaults to UTF-8 without a byte order mark.

```yaml
Type: Encoding
Parameter Sets: Data
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -InputObject
A string or byte array to compress.

```yaml
Type: Object
Parameter Sets: Data
Aliases: None
Possible values:

Required: True
Position: 0
Default value: None
Accept pipeline input: True (ByValue)
Accept wildcard characters: False
```

### -LiteralPath
The file to compress.

```yaml
Type: String
Parameter Sets: File
Aliases: None
Possible values:

Required: True
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Method
GZip, Zstandard, Xz, BZip2, Lz4, Lzip or Brotli.

```yaml
Type: ArchiveCompression
Parameter Sets: Data, File
Aliases: None
Possible values: Stored, Deflate, Deflate64, BZip2, Lzma, Lzma2, Xz, Zstandard, Lz4, GZip, Lzip, UnixCompress, MsZip, Lzx, Quantum, Bcj2, Rar5, RarLegacy, Unknown, Brotli, Shrink, Reduce, Implode, Ppmd, Xpress

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -NoClobber
Fails instead of replacing an existing output file.

```yaml
Type: SwitchParameter
Parameter Sets: File
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -OutputPath
The compressed file to create. An existing file is replaced unless -NoClobber is given.

```yaml
Type: String
Parameter Sets: File
Aliases: None
Possible values:

Required: True
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -PartSize
For Xz and Zstandard: encodes the data in independent parts of this many bytes, from 64 KB to 1 GB, so -ThrottleLimit
threads can encode them at once. The output depends only on the input, the level and this size, never on
-ThrottleLimit. Without it the data is encoded as one part on one thread.

```yaml
Type: Int32
Parameter Sets: Data, File
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -SeekTable
For Zstandard with -PartSize: writes each part as its own frame and appends a seek table (the Zstandard seekable
format), so a reader can decompress a range by decoding only the frames that hold it. Decoders that don't use the
table decode the whole stream only if they read every frame of a multi-frame stream; one that stops after the first
frame returns just the first part.

```yaml
Type: SwitchParameter
Parameter Sets: Data, File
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
Parameter Sets: Data, File
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -ZstandardDictionary
For Zstandard: compresses against this dictionary, from New-OfficeZstandardDictionary or a dictionary file
such as one zstd --train wrote, so small inputs like its samples compress far smaller. Reading the result needs the
same dictionary. It can't be combined with -PartSize.

```yaml
Type: ZstandardDictionary
Parameter Sets: Data, File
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

- `System.Object`

## OUTPUTS

- `System.Byte[]`
- `System.IO.FileInfo`

## RELATED LINKS

- None
