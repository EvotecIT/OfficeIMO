---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Add-OfficePowerPointColumn
## SYNOPSIS
Groups typed content into one column of a designed slide.

## SYNTAX
### Content (Default)
```powershell
Add-OfficePowerPointColumn [-Content] <scriptblock> [-Title <string>] [<CommonParameters>]
```

## DESCRIPTION
Groups typed content into one column of a designed slide.

## EXAMPLES

### EXAMPLE 1
```powershell
PS> PowerPointSlide -Title 'Build or buy' {
    PowerPointColumn -Title 'Build' {
        PowerPointList 'Full control', 'Six months to first release'
    }
    PowerPointColumn -Title 'Buy' {
        PowerPointList 'Live in six weeks', 'Yearly subscription'
    }
}
```

Groups content into two titled columns, which gives the Comparison layout.

### EXAMPLE 2
```powershell
PS> $before = Import-OfficeExcel -Path .\Projects\Northwind-Costs.xlsx -Sheet 'On-premises'
$after = Import-OfficeExcel -Path .\Projects\Northwind-Costs.xlsx -Sheet 'Hosted'
New-OfficePowerPoint -Path .\Projects\Northwind-Costs.pptx {
    PowerPointSlide -Title 'Running costs' -Subtitle 'Before and after the migration'
    PowerPointSlide -Title 'Yearly cost by item' {
        PowerPointColumn -Title 'On-premises' {
            PowerPointChart -InputObject $before -Category Item -Value Cost -Type Pie
            PowerPointParagraph 'USD 412k per year'
        }
        PowerPointColumn -Title 'Hosted' {
            PowerPointChart -InputObject $after -Category Item -Value Cost -Type Pie
            PowerPointParagraph 'USD 268k per year'
        }
    }
}
```

Puts the old and new environments next to each other, each with its own table and chart.

## PARAMETERS

### -Content
Gets or sets the column's content block.

```yaml
Type: ScriptBlock
Parameter Sets: Content
Aliases: None
Possible values:

Required: True
Position: 0
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Title
Gets or sets the column title.

```yaml
Type: String
Parameter Sets: Content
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

- `None`

## OUTPUTS

- `System.Void`

## RELATED LINKS

- None
