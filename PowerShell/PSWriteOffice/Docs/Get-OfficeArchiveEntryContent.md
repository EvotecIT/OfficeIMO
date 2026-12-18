---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Get-OfficeArchiveEntryContent
## SYNOPSIS
Reads one archive member's content as text or as bytes.

## SYNTAX
### PathText (Default)
```powershell
Get-OfficeArchiveEntryContent [-Path] <string> [[-Entry] <string>] [-AdditionalVolume <string[]>] [-Ordinal <Int32>] [-Encoding <Encoding>] [-Options <ArchiveReaderOptions>] [<CommonParameters>]
```

### PathBytes
```powershell
Get-OfficeArchiveEntryContent [-Path] <string> [[-Entry] <string>] -AsByteStream [-AdditionalVolume <string[]>] [-Ordinal <Int32>] [-Options <ArchiveReaderOptions>] [<CommonParameters>]
```

### LiteralPathText
```powershell
Get-OfficeArchiveEntryContent [[-Entry] <string>] -LiteralPath <string> [-AdditionalVolume <string[]>] [-Ordinal <Int32>] [-Encoding <Encoding>] [-Options <ArchiveReaderOptions>] [<CommonParameters>]
```

### LiteralPathBytes
```powershell
Get-OfficeArchiveEntryContent [[-Entry] <string>] -LiteralPath <string> -AsByteStream [-AdditionalVolume <string[]>] [-Ordinal <Int32>] [-Options <ArchiveReaderOptions>] [<CommonParameters>]
```

## DESCRIPTION
The member is decoded and verified before anything is returned. Text uses UTF-8 unless -Encoding names
another encoding. To write members to files, use Expand-OfficeArchive -Entry.

## EXAMPLES

### EXAMPLE 1
```powershell
Get-OfficeArchiveEntryContent -Path ./site.zip -Entry 'docs/readme.md'
            $logo = Get-OfficeArchiveEntryContent -Path ./site.zip -Entry 'images/logo.png' -AsByteStream
```


### EXAMPLE 2
```powershell
$bytes = Get-OfficeArchiveEntryContent -Path ./site.zip -Entry 'images/logo.png' -AsByteStream
[System.IO.File]::WriteAllBytes((Join-Path -Path $PWD -ChildPath 'logo.png'), $bytes)
```

Reads a verified member as bytes and writes them to a new file.

## PARAMETERS

### -AdditionalVolume
Additional volume paths in archive order.

```yaml
Type: String[]
Parameter Sets: PathText, PathBytes, LiteralPathText, LiteralPathBytes
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -AsByteStream
Returns the content as one byte array instead of text.

```yaml
Type: SwitchParameter
Parameter Sets: PathBytes, LiteralPathBytes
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
Parameter Sets: PathText, LiteralPathText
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
Parameter Sets: PathText, PathBytes, LiteralPathText, LiteralPathBytes
Aliases: None
Possible values:

Required: False
Position: 1
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -LiteralPath
Literal path to the archive or its first volume. Binds from the pipeline by property name, including FullName and PSPath.

```yaml
Type: String
Parameter Sets: LiteralPathText, LiteralPathBytes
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
Parameter Sets: PathText, PathBytes, LiteralPathText, LiteralPathBytes
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Ordinal
The member's zero-based source ordinal, as Get-OfficeArchiveEntry reports it. Members piped from Get-OfficeArchiveEntry bind here.

```yaml
Type: Int32
Parameter Sets: PathText, PathBytes, LiteralPathText, LiteralPathBytes
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: True (ByPropertyName)
Accept wildcard characters: False
```

### -Path
Path to the archive or its first volume, with FileSystem wildcard expansion. It must match one file.

```yaml
Type: String
Parameter Sets: PathText, PathBytes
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

- `System.String`
- `System.Byte[]`

## RELATED LINKS

- None
