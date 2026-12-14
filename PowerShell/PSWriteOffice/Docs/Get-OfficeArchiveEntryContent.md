---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Get-OfficeArchiveEntryContent
## SYNOPSIS
Reads one archive member's content as text, as bytes, or into a file.

## SYNTAX
### Text (Default)
```powershell
Get-OfficeArchiveEntryContent [-LiteralPath] <string> [[-Entry] <string>] [-AdditionalVolume <string[]>] [-Ordinal <Int32>] [-Encoding <Encoding>] [-Options <ArchiveReaderOptions>] [<CommonParameters>]
```

### Bytes
```powershell
Get-OfficeArchiveEntryContent [-LiteralPath] <string> [[-Entry] <string>] -AsByteStream [-AdditionalVolume <string[]>] [-Ordinal <Int32>] [-Options <ArchiveReaderOptions>] [<CommonParameters>]
```

### File
```powershell
Get-OfficeArchiveEntryContent [-LiteralPath] <string> [[-Entry] <string>] -Destination <string> [-AdditionalVolume <string[]>] [-Ordinal <Int32>] [-Force] [-Options <ArchiveReaderOptions>] [<CommonParameters>]
```

## DESCRIPTION
The member is decoded and verified before anything is returned or written. Text uses UTF-8 unless -Encoding names
another encoding. -Destination writes the member to a new file; add -Force to replace an existing one.

## EXAMPLES

### EXAMPLE 1
```powershell
Get-OfficeArchiveEntryContent -LiteralPath ./site.zip -Entry 'docs/readme.md'
            Get-OfficeArchiveEntryContent -LiteralPath ./site.zip -Entry 'images/logo.png' -Destination ./logo.png
```


## PARAMETERS

### -AdditionalVolume
Additional volume paths in archive order.

```yaml
Type: String[]
Parameter Sets: Text, Bytes, File
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -AsByteStream
Returns the content as one byte array.

```yaml
Type: SwitchParameter
Parameter Sets: Bytes
Aliases: None
Possible values:

Required: True
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Destination
Writes the content to this file instead of returning it.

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

### -Encoding
Text encoding: a name such as utf8 or unicode, a code page number or an Encoding object. Defaults to UTF-8.

```yaml
Type: Encoding
Parameter Sets: Text
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Entry
The member's path with forward slashes, matched exactly. A name shared by several members must be selected with -Ordinal.

```yaml
Type: String
Parameter Sets: Text, Bytes, File
Aliases: Path
Possible values:

Required: False
Position: 1
Default value: None
Accept pipeline input: True (ByPropertyName)
Accept wildcard characters: False
```

### -Force
Replaces an existing destination file.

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

### -LiteralPath
Literal path to the archive or its first volume.

```yaml
Type: String
Parameter Sets: Text, Bytes, File
Aliases: FullName, PSPath
Possible values:

Required: True
Position: 0
Default value: None
Accept pipeline input: True (ByPropertyName)
Accept wildcard characters: False
```

### -Options
Finite inspection limits and an optional password.

```yaml
Type: ArchiveReaderOptions
Parameter Sets: Text, Bytes, File
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Ordinal
The member's zero-based source ordinal, as Get-OfficeArchiveEntry reports it.

```yaml
Type: Int32
Parameter Sets: Text, Bytes, File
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

- `System.String`
- `System.Byte[]`
- `System.IO.FileInfo`

## RELATED LINKS

- None
