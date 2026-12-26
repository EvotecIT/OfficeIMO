---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# ConvertFrom-OfficeCompressedData
## SYNOPSIS
Decompresses one gzip, Zstandard, xz, bzip2, LZ4, lzip, Unix compress, Brotli or LZMA-alone stream.

## SYNTAX
### Data (Default)
```powershell
ConvertFrom-OfficeCompressedData [-InputObject] <byte[]> [-Method <ArchiveCompression>] [-AsString] [-Encoding <Encoding>] [-ZstandardDictionary <ZstandardDictionary>] [-Options <ArchiveDecompressionOptions>] [-WhatIf] [-Confirm] [<CommonParameters>]
```

### File
```powershell
ConvertFrom-OfficeCompressedData -LiteralPath <string> -OutputPath <string> [-NoClobber] [-Method <ArchiveCompression>] [-ZstandardDictionary <ZstandardDictionary>] [-Options <ArchiveDecompressionOptions>] [-WhatIf] [-Confirm] [<CommonParameters>]
```

## DESCRIPTION
The method is detected from the content; Brotli and LZMA-alone have no signature and need -Method. The whole stream
is decoded and its checksums verified before anything is returned or published. With -LiteralPath, the result is written
to -OutputPath.

## EXAMPLES

### EXAMPLE 1
```powershell
ConvertFrom-OfficeCompressedData -InputObject $bytes -AsString
            ConvertFrom-OfficeCompressedData -LiteralPath ./data.json.zst -OutputPath ./data.json
```


### EXAMPLE 2
```powershell
ConvertFrom-OfficeCompressedData -LiteralPath ./record.json.zst -OutputPath ./record.json -ZstandardDictionary ./records.dict
```


## PARAMETERS

### -AsString
Returns text instead of bytes.

```yaml
Type: SwitchParameter
Parameter Sets: Data
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Encoding
Text encoding for -AsString: a name such as utf8 or unicode, a code page number or an Encoding object. Defaults to UTF-8; a byte order mark selects its own encoding.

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
The compressed bytes.

```yaml
Type: Byte[]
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
The compressed file.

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
The method, when it cannot be detected: Brotli or Lzma.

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

### -Options
Finite limits for the decoded size and decoder memory.

```yaml
Type: ArchiveDecompressionOptions
Parameter Sets: Data, File
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -OutputPath
The file to create. An existing file is replaced unless -NoClobber is given.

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

### -ZstandardDictionary
The Zstandard dictionary the data was compressed with, from New-OfficeZstandardDictionary or a dictionary
file. It takes precedence over the one in -Options.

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

- `System.Byte[]`

## OUTPUTS

- `System.Byte[]`
- `System.String`
- `System.IO.FileInfo`

## RELATED LINKS

- None
