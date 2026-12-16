---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Add-OfficeVisioShape
## SYNOPSIS
Adds a basic shape to the current Visio page.

## SYNTAX
### Page (Default)
```powershell
Add-OfficeVisioShape [[-Text] <string>] [-Type <OfficePresetShapeType>] [-Page <VisioPage>] [-Key <string>] [-Left <OfficeLength>] [-Top <OfficeLength>] [-Width <OfficeLength>] [-Height <OfficeLength>] [-Name <string>] [-NameU <string>] [-FillColor <OfficeColor>] [-FillPattern <Int32>] [-StrokeColor <OfficeColor>] [-StrokeWidth <OfficeLength>] [-StrokeDashStyle <OfficeStrokeDashStyle>] [-Rotation <Double>] [-Bold] [-Italic] [-Strikethrough] [-Underline <OfficeTextDecorationStyle>] [-Font <string>] [-Size <OfficeLength>] [-Color <OfficeColor>] [-Alignment <OfficeAlignment>] [-PassThru] [<CommonParameters>]
```

## DESCRIPTION
Adds a basic shape to the current Visio page.

## EXAMPLES

### EXAMPLE 1
```powershell
PS> New-OfficeVisio -Path .\Flow.vsdx {
    VisioShape -Key intake -Text 'Intake' -Left 1in -Top 1in -Width 1.7in -Height 0.8in -FillColor '#E0F2FE'
    VisioShape -Type Diamond -Key review -Text 'Approved?' -Left 4in -Top 1in -Width 1.2in -Height 1in
}
```

Adds two shapes and registers keys for later connector commands.

### EXAMPLE 2
```powershell
PS> $stages = 'Build', 'Test', 'Staging', 'Production'
New-OfficeVisio -Path .\Diagrams\Pipeline.vsdx -Width 11in -Height 8.5in {
    for ($i = 0; $i -lt $stages.Count; $i++) {
        VisioShape -Key $stages[$i] -Text $stages[$i] -Left "$(0.5 + $i * 2.5)in" -Top 3in -Width 2in -Height 1in
    }
    for ($i = 1; $i -lt $stages.Count; $i++) {
        VisioConnector -From $stages[$i - 1] -To $stages[$i]
    }
}
```

Places one keyed box per stage from left to right on a landscape page and connects each stage to the next.

## PARAMETERS

### -Alignment
Whole-shape horizontal text alignment.

```yaml
Type: OfficeAlignment
Parameter Sets: Page
Aliases: None
Possible values: Left, Center, Right, Justify, Start, End, Distribute

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Bold
Apply bold text; explicit false clears it.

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

### -Color
Text color, including CSS names and theme roles.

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

### -FillColor
Fill color or semantic role resolved through the default Office theme.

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

### -FillPattern
Native fill pattern: 0 has no fill, 1 is solid, and 2 through 40 select built-in patterns.

```yaml
Type: Int32
Parameter Sets: Page
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Font
Font family for the shape's text.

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

### -Height
Shape height. A number means points.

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

### -Italic
Apply italic text; explicit false clears it.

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

### -Key
Key used by connector and layout commands within the block.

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

### -Left
Distance from the page's left edge to the shape's left edge. A number means points.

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

### -Name
Optional shape name; otherwise Key is used.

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

### -NameU
Optional universal shape name.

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
Target page; the current page is used inside a Visio content block.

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

### -Rotation
Clockwise rotation in degrees.

```yaml
Type: Double
Parameter Sets: Page
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Size
Font size; a number means points.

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

### -Strikethrough
Apply one strikethrough line; explicit false clears it.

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

### -StrokeColor
Outline color or semantic role resolved through the default Office theme.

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
Outline dash style.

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
Outline width. A number means points.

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

### -Text
Text placed inside the shape.

```yaml
Type: String
Parameter Sets: Page
Aliases: None
Possible values:

Required: False
Position: 0
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Top
Distance from the page's top edge to the shape's top edge. A number means points.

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

### -Type
Shape geometry. Defaults to Rectangle.

```yaml
Type: OfficePresetShapeType
Parameter Sets: Page
Aliases: None
Possible values: Rectangle, Ellipse, Diamond, Triangle, Hexagon, Pentagon, Parallelogram, Trapezoid, FlowChartProcess, FlowChartDecision

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Underline
Native Visio underline variant.

```yaml
Type: OfficeTextDecorationStyle
Parameter Sets: Page
Aliases: None
Possible values: None, Single, Double

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Width
Shape width. A number means points.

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

### CommonParameters
This cmdlet supports the common parameters: -Debug, -ErrorAction, -ErrorVariable, -InformationAction, -InformationVariable, -OutVariable, -OutBuffer, -PipelineVariable, -Verbose, -WarningAction, and -WarningVariable. For more information, see [about_CommonParameters](http://go.microsoft.com/fwlink/?LinkID=113216).

## INPUTS

- `OfficeIMO.Visio.VisioPage`

## OUTPUTS

- `OfficeIMO.Visio.VisioShape`

## RELATED LINKS

- None
