---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Get-OfficeEntityScheme
## SYNOPSIS
Lists registered identifier schemes and their validation rules.

## SYNTAX
### __AllParameterSets
```powershell
Get-OfficeEntityScheme [[-Scheme] <string>] [-Country <string>] [-Kind <string>] [<CommonParameters>]
```

## DESCRIPTION
Lists registered identifier schemes and their validation rules.

## EXAMPLES

### EXAMPLE 1
```powershell
Get-OfficeEntityScheme -Country PL
```


### EXAMPLE 2
```powershell
PS> Get-OfficeEntityScheme -Scheme IBAN
```

Look up a scheme by identifier.

## PARAMETERS

### -Country
Filter by country code.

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

### -Kind
Filter by entity kind.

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

### -Scheme
Filter by scheme identifier.

```yaml
Type: String
Parameter Sets: __AllParameterSets
Aliases: None
Possible values:

Required: False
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

- `OfficeIMO.Entities.EntityScheme`

## RELATED LINKS

- None
