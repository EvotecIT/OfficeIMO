---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Test-OfficeEntity
## SYNOPSIS
Checks an identifier against a local scheme and reports its validation status.

## SYNTAX
### __AllParameterSets
```powershell
Test-OfficeEntity [-Value] <string> -Scheme <string> [-IncludeValue] [<CommonParameters>]
```

## DESCRIPTION
Checks an identifier against a local scheme and reports its validation status.

## EXAMPLES

### EXAMPLE 1
```powershell
Test-OfficeEntity -Scheme PL.NIP -Value '5260001246'
```


## PARAMETERS

### -IncludeValue
Return the original value and available normalized and formatted spellings.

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

### -Scheme
Scheme identifier from Get-OfficeEntityScheme.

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

### -Value
Identifier to validate.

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

- `System.Management.Automation.PSObject`

## RELATED LINKS

- None
