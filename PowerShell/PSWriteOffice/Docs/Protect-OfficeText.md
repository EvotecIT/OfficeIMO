---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Protect-OfficeText
## SYNOPSIS
Masks recognized identifiers in each input string.

## SYNTAX
### __AllParameterSets
```powershell
Protect-OfficeText [-Text] <string> [-Entity <string[]>] [-MinimumConfidence <double>] [-MaskStyle <EntityMaskStyle>] [-PseudonymKey <byte[]>] [<CommonParameters>]
```

## DESCRIPTION
Masks recognized identifiers in each input string.

## EXAMPLES

### EXAMPLE 1
```powershell
Protect-OfficeText -Text $text -Entity Email
```


### EXAMPLE 2
```powershell
PS> Protect-OfficeText -Text $text -Entity Email -MaskStyle Fixed
```

Use a fixed character for the whole address.

## PARAMETERS

### -Entity
Entity kinds or scheme IDs. Omit to mask all recognized identifiers.

```yaml
Type: String[]
Parameter Sets: __AllParameterSets
Aliases: Kind, Scheme
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -MaskStyle
Replacement style. Partial preserves the part allowed by the scheme.

```yaml
Type: EntityMaskStyle
Parameter Sets: __AllParameterSets
Aliases: None
Possible values: KindLabel, Fixed, Partial, Pseudonym

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -MinimumConfidence
Lowest confidence to mask.

```yaml
Type: Double
Parameter Sets: __AllParameterSets
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -PseudonymKey
Secret key for deterministic pseudonyms.

```yaml
Type: Byte[]
Parameter Sets: __AllParameterSets
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Text
Text to mask.

```yaml
Type: String
Parameter Sets: __AllParameterSets
Aliases: None
Possible values:

Required: True
Position: 0
Default value: None
Accept pipeline input: True (ByValue)
Accept wildcard characters: False
```

### CommonParameters
This cmdlet supports the common parameters: -Debug, -ErrorAction, -ErrorVariable, -InformationAction, -InformationVariable, -OutVariable, -OutBuffer, -PipelineVariable, -Verbose, -WarningAction, and -WarningVariable. For more information, see [about_CommonParameters](http://go.microsoft.com/fwlink/?LinkID=113216).

## INPUTS

- `System.String`

## OUTPUTS

- `System.String`

## RELATED LINKS

- None
