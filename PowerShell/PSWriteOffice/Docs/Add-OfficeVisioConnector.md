---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Add-OfficeVisioConnector
## SYNOPSIS
Adds a connector between two Visio shapes.

## SYNTAX
### Page (Default)
```powershell
Add-OfficeVisioConnector -From <Object> -To <Object> [-Page <VisioPage>] [-Kind <OfficeConnectorKind>] [-FromSide <VisioSide>] [-ToSide <VisioSide>] [-Label <string>] [-StrokeColor <OfficeColor>] [-StrokeWidth <OfficeLength>] [-StrokeDashStyle <OfficeStrokeDashStyle>] [-StartArrow <OfficeLineMarkerKind>] [-EndArrow <OfficeLineMarkerKind>] [-PassThru] [<CommonParameters>]
```

## DESCRIPTION
Adds a connector between two Visio shapes.

## EXAMPLES

### EXAMPLE 1
```powershell
PS> New-OfficeVisio -Path .\Flow.vsdx {
    VisioShape -Key source -Text 'Source' -Left 1in -Top 1in
    VisioShape -Key target -Text 'Target' -Left 4in -Top 1in
    VisioConnector -From source -To target -Kind Elbow -EndArrow Triangle -Label 'sync'
}
```

Adds a routed connector between shapes registered in the current DSL scope.

### EXAMPLE 2
```powershell
PS> New-OfficeVisio -Path .\Diagrams\Integration.vsdx {
    VisioShape -Key crm -Text 'CRM' -Left 0.5in -Top 1in
    VisioShape -Key bus -Text 'Service bus' -Left 3.25in -Top 3in
    VisioShape -Key erp -Text 'ERP' -Left 6in -Top 1in
    VisioConnector -From crm -To bus -Kind Elbow -FromSide Bottom -ToSide Left -Label 'Customer events' -EndArrow Triangle
    VisioConnector -From bus -To erp -Kind Elbow -FromSide Right -ToSide Bottom -Label 'Orders' -EndArrow Triangle
}
```

Connects shapes side to side with right-angle connectors, labels and arrowheads.

## PARAMETERS

### -EndArrow
Arrowhead at the end of the connector.

```yaml
Type: OfficeLineMarkerKind
Parameter Sets: Page
Aliases: None
Possible values: None, Triangle, Stealth, Diamond, Oval, Arrow

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -From
Source shape object or a registered key, id or name.

```yaml
Type: Object
Parameter Sets: Page
Aliases: None
Possible values:

Required: True
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -FromSide
Preferred source shape side.

```yaml
Type: VisioSide
Parameter Sets: Page
Aliases: None
Possible values: Auto, Left, Right, Bottom, Top

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Kind
Line geometry: Straight, Elbow or Curved. Omit to let Visio route the connector dynamically.

```yaml
Type: OfficeConnectorKind
Parameter Sets: Page
Aliases: None
Possible values: Straight, Elbow, Curved

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Label
Connector label.

```yaml
Type: String
Parameter Sets: Page
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Page
Target page. Optional inside VisioPage or OfficeVisio.

```yaml
Type: VisioPage
Parameter Sets: Page
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: True (ByValue)
Accept wildcard characters: False
```

### -PassThru
Emit the object created or changed by the command.

```yaml
Type: SwitchParameter
Parameter Sets: Page
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -StartArrow
Arrowhead at the start of the connector.

```yaml
Type: OfficeLineMarkerKind
Parameter Sets: Page
Aliases: None
Possible values: None, Triangle, Stealth, Diamond, Oval, Arrow

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -StrokeColor
Line color or semantic role resolved through the default Office theme.

```yaml
Type: OfficeColor
Parameter Sets: Page
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -StrokeDashStyle
Line dash style.

```yaml
Type: OfficeStrokeDashStyle
Parameter Sets: Page
Aliases: None
Possible values: Solid, Dash, Dot, DashDot, DashDotDot, LongDash, LongDashDot, LongDashDotDot, SystemDash, SystemDot, SystemDashDot, SystemDashDotDot

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -StrokeWidth
Line width. A number means points.

```yaml
Type: OfficeLength
Parameter Sets: Page
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -To
Target shape object or a registered key, id or name.

```yaml
Type: Object
Parameter Sets: Page
Aliases: None
Possible values:

Required: True
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -ToSide
Preferred target shape side.

```yaml
Type: VisioSide
Parameter Sets: Page
Aliases: None
Possible values: Auto, Left, Right, Bottom, Top

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### CommonParameters
This cmdlet supports the common parameters: -Debug, -ErrorAction, -ErrorVariable, -InformationAction, -InformationVariable, -OutVariable, -OutBuffer, -PipelineVariable, -Verbose, -WarningAction, and -WarningVariable. For more information, see [about_CommonParameters](http://go.microsoft.com/fwlink/?LinkID=113216).

## INPUTS

- `OfficeIMO.Visio.VisioPage`

## OUTPUTS

- `OfficeIMO.Visio.VisioConnector`

## RELATED LINKS

- None
