---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Set-OfficeArchiveEntry
## SYNOPSIS
Adds or replaces one member of a ZIP, TAR or 7z archive.

## SYNTAX
### PathValue (Default)
```powershell
Set-OfficeArchiveEntry [-Path] <string> [-Entry] <string> [-Value] <Object> [-Encoding <Encoding>] [-CompressionLevel <ArchiveCompressionLevel>] [-Options <ArchiveReaderOptions>] [-WhatIf] [-Confirm] [<CommonParameters>]
```

### PathFile
```powershell
Set-OfficeArchiveEntry [-Path] <string> [-Entry] <string> -ContentPath <string> [-CompressionLevel <ArchiveCompressionLevel>] [-Options <ArchiveReaderOptions>] [-WhatIf] [-Confirm] [<CommonParameters>]
```

### LiteralPathValue
```powershell
Set-OfficeArchiveEntry [-Entry] <string> [-Value] <Object> -LiteralPath <string> [-Encoding <Encoding>] [-CompressionLevel <ArchiveCompressionLevel>] [-Options <ArchiveReaderOptions>] [-WhatIf] [-Confirm] [<CommonParameters>]
```

### LiteralPathFile
```powershell
Set-OfficeArchiveEntry [-Entry] <string> -LiteralPath <string> -ContentPath <string> [-CompressionLevel <ArchiveCompressionLevel>] [-Options <ArchiveReaderOptions>] [-WhatIf] [-Confirm] [<CommonParameters>]
```

## DESCRIPTION
The member takes the content of -Value (a string, written as UTF-8 unless -Encoding names another encoding, or a byte
array) or of the file at -ContentPath. A member with the same path is replaced in place; otherwise the member is added at
the end. ZIP members that do not change keep their compressed bytes; TAR and 7z archives are rewritten. The archive is
replaced only when the new one is complete.

## EXAMPLES

### EXAMPLE 1
```powershell
Set-OfficeArchiveEntry -Path ./site.zip -Entry 'config/app.json' -Value '{ "debug": false }'
            Set-OfficeArchiveEntry -Path ./site.zip -Entry 'images/logo.png' -ContentPath ./logo.png
```


### EXAMPLE 2
```powershell
Set-OfficeArchiveEntry -Path ./site.zip -Entry 'images/logo.png' -ContentPath ./logo.png
```

Take the member's content from a file.

## PARAMETERS

### -CompressionLevel
Encoder effort for rewritten content.

```yaml
Type: ArchiveCompressionLevel
Parameter Sets: PathValue, PathFile, LiteralPathValue, LiteralPathFile
Aliases: None
Possible values: Default, Fastest, Fast, Best, Smallest

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -ContentPath
Literal path of a local file whose content becomes the member's.

```yaml
Type: String
Parameter Sets: PathFile, LiteralPathFile
Aliases: None
Possible values:

Required: True
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Encoding
Text encoding for a string value: a name such as utf8 or unicode, a code page number or an Encoding object. Defaults to UTF-8 without a byte order mark.

```yaml
Type: Encoding
Parameter Sets: PathValue, LiteralPathValue
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Entry
The member's path with forward slashes.

```yaml
Type: String
Parameter Sets: PathValue, PathFile, LiteralPathValue, LiteralPathFile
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
Parameter Sets: LiteralPathValue, LiteralPathFile
Aliases: FullName, PSPath
Possible values:

Required: True
Position: named
Default value: None
Accept pipeline input: True (ByPropertyName)
Accept wildcard characters: False
```

### -Options
Finite limits and an optional password for reading the existing archive.

```yaml
Type: ArchiveReaderOptions
Parameter Sets: PathValue, PathFile, LiteralPathValue, LiteralPathFile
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
Parameter Sets: PathValue, PathFile
Aliases: None
Possible values:

Required: True
Position: 0
Default value: None
Accept pipeline input: False
Accept wildcard characters: True
```

### -Value
The new content: a string or a byte array.

```yaml
Type: Object
Parameter Sets: PathValue, LiteralPathValue
Aliases: None
Possible values:

Required: True
Position: 2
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
