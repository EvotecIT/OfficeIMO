---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Remove-OfficePowerPointSection
## SYNOPSIS
Removes the first section matching the supplied name.

## SYNTAX
### Document (Default)
```powershell
Remove-OfficePowerPointSection [-Name] <string> [-Document <PowerPointDocument>] [-RemoveSlides] [-CaseSensitive] [-WhatIf] [-Confirm] [<CommonParameters>]
```

## DESCRIPTION
The section's slides join the section before it, or the one after it when it's the first. Removing the only section keeps its slides without a section. Use -RemoveSlides to delete them with the section.

## EXAMPLES

### EXAMPLE 1
```powershell
Remove-OfficePowerPointSection -Document $deck -Name Appendix
```


### EXAMPLE 2
```powershell
Remove-OfficePowerPointSection -Document $deck -Name Drafts -RemoveSlides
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

### -RemoveSlides
Gets or sets whether the section's slides are deleted with it.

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

### CommonParameters
This cmdlet supports the common parameters: -Debug, -ErrorAction, -ErrorVariable, -InformationAction, -InformationVariable, -OutVariable, -OutBuffer, -PipelineVariable, -Verbose, -WarningAction, and -WarningVariable. For more information, see [about_CommonParameters](http://go.microsoft.com/fwlink/?LinkID=113216).

## INPUTS

- `OfficeIMO.PowerPoint.PowerPointDocument`

## OUTPUTS

- `System.Void`

## RELATED LINKS

- None
