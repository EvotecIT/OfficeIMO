---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Add-OfficePowerPointShape
## SYNOPSIS
Adds a native preset shape at physical coordinates or on the theme grid.

## SYNTAX
### Shape (Default)
```powershell
Add-OfficePowerPointShape [-Slide <PowerPointSlideSelector>] [-Type <OfficePresetShapeType>] [-Name <string>] [-FillColor <OfficeColor>] [-StrokeColor <OfficeColor>] [-StrokeWidth <OfficeLength>] [-StrokeDashStyle <OfficeStrokeDashStyle>] [-Rotation <Double>] [-AltText <string>] [-Left <OfficeLength>] [-Top <OfficeLength>] [-Width <OfficeLength>] [-Height <OfficeLength>] [-Column <Int32>] [-Span <Int32>] [-PassThru] [<CommonParameters>]
```

## DESCRIPTION
Adds a native preset shape at physical coordinates or on the theme grid.

## EXAMPLES

### EXAMPLE 1
```powershell
PowerPointSlide -Title 'Service health' {
    PowerPointShape -Type Ellipse -Name 'Healthy' -FillColor Success -Left 2cm -Top 4cm -Width 2cm -Height 2cm
}
```


### EXAMPLE 2
```powershell
PS> $services = Import-OfficeExcel -Path .\Reports\Ops-October.xlsx -Sheet 'Status'
New-OfficePowerPoint -Path .\Reports\Status-Board.pptx {
    PowerPointSlide -Title 'Service status board' {
        $lights = foreach ($service in $services) {
            $color = switch ($service.State) { 'Healthy' { 'Success' } 'Degraded' { 'Warning' } default { 'Danger' } }
            PowerPointShape -Type Ellipse -Name "Status-$($service.Name)" -FillColor $color -Left 2cm -Top 8cm -Width 2cm -Height 2cm -PassThru
        }
        $lights | Set-OfficePowerPointShapeLayout -Distribute Horizontal -ToSlide -Margin 2cm
    }
}
```

Adds one named circle per service in its status color and spaces them evenly across the slide.

## PARAMETERS

### -AltText
Gets or sets the accessible description.

```yaml
Type: String
Parameter Sets: Shape
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Column
Gets or sets the one-based theme grid column; explicit Left overrides its position.

```yaml
Type: Int32
Parameter Sets: Shape
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -FillColor
Gets or sets the fill color or theme role; explicit null clears the local override.

```yaml
Type: OfficeColor
Parameter Sets: Shape
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Height
Gets or sets the height; omission uses the native default.

```yaml
Type: OfficeLength
Parameter Sets: Shape
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Left
Gets or sets the left coordinate; numbers mean points.

```yaml
Type: OfficeLength
Parameter Sets: Shape
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Name
Gets or sets the native shape name.

```yaml
Type: String
Parameter Sets: Shape
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -PassThru
Gets or sets whether the live native shape is returned.

```yaml
Type: SwitchParameter
Parameter Sets: Shape
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Rotation
Gets or sets the clockwise rotation in degrees.

```yaml
Type: Double
Parameter Sets: Shape
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Slide
Gets or sets a native slide or one-based position; omission uses the current slide block.

```yaml
Type: PowerPointSlideSelector
Parameter Sets: Shape
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: True (ByValue)
Accept wildcard characters: False
```

### -Span
Gets or sets the number of grid columns; the default is twelve, and explicit Width overrides it.

```yaml
Type: Int32
Parameter Sets: Shape
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -StrokeColor
Gets or sets the stroke color or theme role; explicit null clears the local override.

```yaml
Type: OfficeColor
Parameter Sets: Shape
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -StrokeDashStyle
Gets or sets the stroke dash pattern.

```yaml
Type: OfficeStrokeDashStyle
Parameter Sets: Shape
Aliases: None
Possible values: Solid, Dash, Dot, DashDot, DashDotDot, LongDash, LongDashDot, LongDashDotDot, SystemDash, SystemDot, SystemDashDot, SystemDashDotDot

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -StrokeWidth
Gets or sets the stroke thickness; numbers mean points.

```yaml
Type: OfficeLength
Parameter Sets: Shape
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Top
Gets or sets the top coordinate; numbers mean points.

```yaml
Type: OfficeLength
Parameter Sets: Shape
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Type
Gets or sets the native preset geometry.

```yaml
Type: OfficePresetShapeType
Parameter Sets: Shape
Aliases: None
Possible values: Line, LineInverse, Triangle, RightTriangle, Rectangle, Diamond, Parallelogram, Trapezoid, NonIsoscelesTrapezoid, Pentagon, Hexagon, Heptagon, Octagon, Decagon, Dodecagon, Star4, Star5, Star6, Star7, Star8, Star10, Star12, Star16, Star24, Star32, RoundRectangle, Round1Rectangle, Round2SameRectangle, Round2DiagonalRectangle, SnipRoundRectangle, Snip1Rectangle, Snip2SameRectangle, Snip2DiagonalRectangle, Plaque, Ellipse, Teardrop, HomePlate, Chevron, PieWedge, Pie, BlockArc, Donut, NoSmoking, RightArrow, LeftArrow, UpArrow, DownArrow, StripedRightArrow, NotchedRightArrow, BentUpArrow, LeftRightArrow, UpDownArrow, LeftUpArrow, LeftRightUpArrow, QuadArrow, LeftArrowCallout, RightArrowCallout, UpArrowCallout, DownArrowCallout, LeftRightArrowCallout, UpDownArrowCallout, QuadArrowCallout, BentArrow, UTurnArrow, CircularArrow, LeftCircularArrow, LeftRightCircularArrow, CurvedRightArrow, CurvedLeftArrow, CurvedUpArrow, CurvedDownArrow, SwooshArrow, Cube, Can, LightningBolt, Heart, Sun, Moon, SmileyFace, IrregularSeal1, IrregularSeal2, FoldedCorner, Bevel, Frame, HalfFrame, Corner, DiagonalStripe, Chord, Arc, LeftBracket, RightBracket, LeftBrace, RightBrace, BracketPair, BracePair, StraightConnector1, BentConnector2, BentConnector3, BentConnector4, BentConnector5, CurvedConnector2, CurvedConnector3, CurvedConnector4, CurvedConnector5, Callout1, Callout2, Callout3, AccentCallout1, AccentCallout2, AccentCallout3, BorderCallout1, BorderCallout2, BorderCallout3, AccentBorderCallout1, AccentBorderCallout2, AccentBorderCallout3, WedgeRectangleCallout, WedgeRoundRectangleCallout, WedgeEllipseCallout, CloudCallout, Cloud, Ribbon, Ribbon2, EllipseRibbon, EllipseRibbon2, LeftRightRibbon, VerticalScroll, HorizontalScroll, Wave, DoubleWave, Plus, FlowChartProcess, FlowChartDecision, FlowChartInputOutput, FlowChartPredefinedProcess, FlowChartInternalStorage, FlowChartDocument, FlowChartMultidocument, FlowChartTerminator, FlowChartPreparation, FlowChartManualInput, FlowChartManualOperation, FlowChartConnector, FlowChartPunchedCard, FlowChartPunchedTape, FlowChartSummingJunction, FlowChartOr, FlowChartCollate, FlowChartSort, FlowChartExtract, FlowChartMerge, FlowChartOfflineStorage, FlowChartOnlineStorage, FlowChartMagneticTape, FlowChartMagneticDisk, FlowChartMagneticDrum, FlowChartDisplay, FlowChartDelay, FlowChartAlternateProcess, FlowChartOffpageConnector, ActionButtonBlank, ActionButtonHome, ActionButtonHelp, ActionButtonInformation, ActionButtonForwardNext, ActionButtonBackPrevious, ActionButtonEnd, ActionButtonBeginning, ActionButtonReturn, ActionButtonDocument, ActionButtonSound, ActionButtonMovie, Gear6, Gear9, Funnel, MathPlus, MathMinus, MathMultiply, MathDivide, MathEqual, MathNotEqual, CornerTabs, SquareTabs, PlaqueTabs, ChartX, ChartStar, ChartPlus

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Width
Gets or sets the width; omission uses the native default.

```yaml
Type: OfficeLength
Parameter Sets: Shape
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

- `PSWriteOffice.Foundation.PowerPointSlideSelector`: A live slide or a one-based slide position in a document.

## OUTPUTS

- `OfficeIMO.PowerPoint.PowerPointAutoShape`

## RELATED LINKS

- None
