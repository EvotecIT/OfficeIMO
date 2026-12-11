---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# New-OfficeZstandardDictionary
## SYNOPSIS
Trains a Zstandard dictionary from sample files, for compressing many small, similar inputs.

## SYNTAX
### __AllParameterSets
```powershell
New-OfficeZstandardDictionary [-Path] <string[]> [-MaxSize <int>] [-Id <uint>] [-DestinationPath <string>] [-Force] [<CommonParameters>]
```

## DESCRIPTION
Each file is one sample, such as a JSON record, log message or small document, as it will be compressed later. The
dictionary keeps content that several samples share, with entropy tables for them, so later inputs like them compress
far smaller. Pass it to ConvertTo-OfficeCompressedData -ZstandardDictionary, and to ConvertFrom-OfficeCompressedData
through -Options to read the result. With -DestinationPath it is also saved, in the format zstd -D reads.

## EXAMPLES

### EXAMPLE 1
```powershell
$dictionary = New-OfficeZstandardDictionary -Path ./samples/*.json -DestinationPath ./records.dict
$bytes = ConvertTo-OfficeCompressedData -LiteralPath ./record.json -DestinationPath ./record.json.zst -Method Zstandard -ZstandardDictionary $dictionary
ConvertFrom-OfficeCompressedData -LiteralPath ./record.json.zst -DestinationPath ./record.json -Options @{ ZstandardDictionary = $dictionary }
```


### EXAMPLE 2
```powershell
$dictionary = [OfficeIMO.Archives.ZstandardDictionary]::Load([IO.File]::ReadAllBytes('./records.dict'))
```


## PARAMETERS

### -DestinationPath
Also saves the dictionary to this file. It must not exist unless -Force is given.

```yaml
Type: String
Parameter Sets: __AllParameterSets
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Force
Replaces an existing -DestinationPath file.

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

### -Id
The dictionary ID that compressed data records. Defaults to one derived from the dictionary content.

```yaml
Type: UInt32
Parameter Sets: __AllParameterSets
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -MaxSize
The largest dictionary to write, from 1 KB to 4 MB. Defaults to 110 KB.

```yaml
Type: Int32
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
The sample files. Wildcards are expanded.

```yaml
Type: String[]
Parameter Sets: __AllParameterSets
Aliases: FullName
Possible values:

Required: True
Position: 0
Default value: None
Accept pipeline input: True (ByValue, ByPropertyName)
Accept wildcard characters: False
```

### CommonParameters
This cmdlet supports the common parameters: -Debug, -ErrorAction, -ErrorVariable, -InformationAction, -InformationVariable, -OutVariable, -OutBuffer, -PipelineVariable, -Verbose, -WarningAction, and -WarningVariable. For more information, see [about_CommonParameters](http://go.microsoft.com/fwlink/?LinkID=113216).

## INPUTS

- `System.String[]`

## OUTPUTS

- `OfficeIMO.Archives.ZstandardDictionary`

## RELATED LINKS

- None
