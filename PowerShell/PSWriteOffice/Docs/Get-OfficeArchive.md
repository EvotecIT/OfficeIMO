---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Get-OfficeArchive
## SYNOPSIS
Lists authored archive members or verifies their complete payloads.

## SYNTAX
### __AllParameterSets
```powershell
Get-OfficeArchive [-LiteralPath] <string> [-AdditionalVolume <string[]>] [-Verify] [-Ordinal <int[]>] [-Options <ArchiveInspectionOptions>] [<CommonParameters>]
```

## DESCRIPTION
Inventory preserves source order and does not extract files. With Verify, the result records the actual integrity
checks and any unsupported or unreadable members. Supply additional RAR5 volumes in their original order.

## EXAMPLES

### EXAMPLE 1
```powershell
Get-OfficeArchive -LiteralPath ./documents.zip
            Get-OfficeArchive -LiteralPath ./documents.zip -Verify -Ordinal 0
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

### -LiteralPath
Literal path to the archive or the first volume of a RAR5 set.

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

### -Options
Finite inspection limits and optional ZIP password.

```yaml
Type: ArchiveInspectionOptions
Parameter Sets: __AllParameterSets
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Ordinal
Source ordinals to verify, in requested order. Omit for all members.

```yaml
Type: Int32[]
Parameter Sets: __AllParameterSets
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Verify
Read and verify selected members rather than listing metadata.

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

- `System.String`

## OUTPUTS

- `OfficeIMO.Archives.ArchiveInspectionEntry`
- `OfficeIMO.Archives.ArchiveMemberVerification`

## RELATED LINKS

- None
