---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Expand-OfficeArchive
## SYNOPSIS
Extracts verified archive members to a new directory.

## SYNTAX
### __AllParameterSets
```powershell
Expand-OfficeArchive [-LiteralPath] <string> -Destination <string> [-AdditionalVolume <string[]>] [-Entry <string[]>] [-WhatIf] [-Confirm] [<CommonParameters>]
```

## DESCRIPTION
The archive engine verifies the selected content before publishing the directory. Use WhatIf to preview
the requested publication. Select members by their portable relative names. The result's Files collection lists the files that were published.

## EXAMPLES

### EXAMPLE 1
```powershell
Expand-OfficeArchive -LiteralPath ./documents.zip -Destination ./unpacked -Entry 'one.txt','notes/two.txt'
```


## PARAMETERS

### -AdditionalVolume
Additional RAR5 volume paths in archive order.

```yaml
Type: String[]
Parameter Sets: __AllParameterSets
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Destination
New output directory.

```yaml
Type: String
Parameter Sets: __AllParameterSets
Aliases: None
Possible values:

Required: True
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Entry
One or more normalized portable file paths. Matching is exact and case-sensitive. Names with no match are skipped.
Omit this parameter to select all members. Extraction fails when a selected member has an unsupported type.
For TAR archives containing symbolic links, list the regular files explicitly.

```yaml
Type: String[]
Parameter Sets: __AllParameterSets
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -LiteralPath
Literal path to the archive or the first volume of a RAR5 set.

```yaml
Type: String
Parameter Sets: __AllParameterSets
Aliases: None
Possible values:

Required: True
Position: 0
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### CommonParameters
This cmdlet supports the common parameters: -Debug, -ErrorAction, -ErrorVariable, -InformationAction, -InformationVariable, -OutVariable, -OutBuffer, -PipelineVariable, -Verbose, -WarningAction, and -WarningVariable. For more information, see [about_CommonParameters](http://go.microsoft.com/fwlink/?LinkID=113216).

## INPUTS

- `None`

## OUTPUTS

- `OfficeIMO.Archives.ArchiveExtractionResult`

## RELATED LINKS

- None
