---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Move-OfficePowerPointSection
## SYNOPSIS
Moves the first section matching the supplied name, with its slides, to a new position.

## SYNTAX
### Document (Default)
```powershell
Move-OfficePowerPointSection [-Name] <string> [-Position] <int> [-Document <PowerPointDocument>] [-CaseSensitive] [-PassThru] [<CommonParameters>]
```

## DESCRIPTION
Moves the first section matching the supplied name, with its slides, to a new position.

## EXAMPLES

### EXAMPLE 1
```powershell
Move-OfficePowerPointSection -Document $deck -Name Summary -Position 1
```


### EXAMPLE 2
```powershell
$section = Move-OfficePowerPointSection -Document $deck -Name Appendix -Position 4 -PassThru
```


## PARAMETERS

### -CaseSensitive
Gets or sets whether name matching is case-sensitive.

```yaml
Type: SwitchParameter
Parameter Sets: Document
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Document
Gets or sets the live document; omission uses its enclosing content block.

```yaml
Type: PowerPointDocument
Parameter Sets: Document
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: True (ByValue)
Accept wildcard characters: False
```

### -Name
Gets or sets the section name.

```yaml
Type: String
Parameter Sets: Document
Aliases: None
Possible values:

Required: True
Position: 0
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -PassThru
Gets or sets whether the moved section is returned.

```yaml
Type: SwitchParameter
Parameter Sets: Document
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Position
Gets or sets the position the section moves to, starting at 1.

```yaml
Type: Int32
Parameter Sets: Document
Aliases: None
Possible values:

Required: True
Position: 1
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### CommonParameters
This cmdlet supports the common parameters: -Debug, -ErrorAction, -ErrorVariable, -InformationAction, -InformationVariable, -OutVariable, -OutBuffer, -PipelineVariable, -Verbose, -WarningAction, and -WarningVariable. For more information, see [about_CommonParameters](http://go.microsoft.com/fwlink/?LinkID=113216).

## INPUTS

- `OfficeIMO.PowerPoint.PowerPointDocument`

## OUTPUTS

- `OfficeIMO.PowerPoint.PowerPointSectionInfo`

## RELATED LINKS

- None
