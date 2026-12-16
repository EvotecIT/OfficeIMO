---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Add-OfficePowerPointLocation
## SYNOPSIS
Adds a named location to a coverage slide.

## SYNTAX
### Location (Default)
```powershell
Add-OfficePowerPointLocation [-Name] <string> -MapLeft <double> -MapTop <double> [-Detail <string>] [<CommonParameters>]
```

## DESCRIPTION
Adds a named location to a coverage slide.

## EXAMPLES

### EXAMPLE 1
```powershell
PS> PowerPointSlide -Title 'Regional coverage' {
    PowerPointLocation 'Dublin' -MapLeft 0.45 -MapTop 0.3 -Detail 'Primary operations'
}
```

Adds a location, which gives the slide the Coverage layout; the map position is a fraction of the map area.

### EXAMPLE 2
```powershell
PS> $sites = Import-OfficeExcel -Path .\Inventory\Sites.xlsx -Sheet 'Data centers'
New-OfficePowerPoint -Path .\Inventory\Coverage.pptx {
    PowerPointSlide -Title 'Where we run' -Subtitle 'Data centers and roles'
    PowerPointSlide -Title 'Data centers' {
        foreach ($site in $sites) {
            PowerPointLocation $site.City -MapLeft $site.MapLeft -MapTop $site.MapTop -Detail $site.Role
        }
    }
}
```

Pins every data center from a worksheet with its role as the detail text.

## PARAMETERS

### -Detail
Gets or sets the location detail.

```yaml
Type: String
Parameter Sets: Location
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -MapLeft
Gets or sets the horizontal fraction of the map.

```yaml
Type: Double
Parameter Sets: Location
Aliases: None
Possible values:

Required: True
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -MapTop
Gets or sets the vertical fraction of the map.

```yaml
Type: Double
Parameter Sets: Location
Aliases: None
Possible values:

Required: True
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Name
Gets or sets the location name.

```yaml
Type: String
Parameter Sets: Location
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
