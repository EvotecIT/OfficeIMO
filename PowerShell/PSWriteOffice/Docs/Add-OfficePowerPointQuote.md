---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Add-OfficePowerPointQuote
## SYNOPSIS
Adds a quotation and attribution to the current designed slide.

## SYNTAX
### Text (Default)
```powershell
Add-OfficePowerPointQuote [-Text] <string> [[-Attribution] <string>] [<CommonParameters>]
```

## DESCRIPTION
Adds a quotation and attribution to the current designed slide.

## EXAMPLES

### EXAMPLE 1
```powershell
PS> PowerPointSlide {
    PowerPointQuote 'The new intake form cut our wait time in half.' 'Anna Nowak, East depot'
}
```

A slide with only a quote gets the Quote layout.

### EXAMPLE 2
```powershell
PS> $comments = Import-OfficeExcel -Path .\Survey\Results.xlsx -Sheet 'Comments'
$best = $comments | Sort-Object -Property Rating -Descending | Select-Object -First 1
New-OfficePowerPoint -Path .\Survey\Review.pptx -Author 'Service desk' -Date (Get-Date) {
    PowerPointSlide -Title 'Service desk survey' -Subtitle 'October 2026'
    PowerPointSlide {
        PowerPointQuote $best.Comment "$($best.Name), $($best.Site)"
    }
    PowerPointSlide -Title 'Thank you'
}
```

Puts the top-rated survey comment on its own slide before the closing slide.

## PARAMETERS

### -Attribution
Gets or sets the attribution.

```yaml
Type: String
Parameter Sets: Text
Aliases: None
Possible values:

Required: False
Position: 1
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Text
Gets or sets the text.

```yaml
Type: String
Parameter Sets: Text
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

- `System.Void`

## RELATED LINKS

- None
