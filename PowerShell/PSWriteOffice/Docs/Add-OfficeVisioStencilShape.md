---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Add-OfficeVisioStencilShape
## SYNOPSIS
Adds a stencil shape to the current Visio page.

## SYNTAX
### Catalog (Default)
```powershell
Add-OfficeVisioStencilShape [-Stencil] <string> [[-Text] <string>] [-Catalog <Object>] [-Page <VisioPage>] [-Key <string>] [-Left <OfficeLength>] [-Top <OfficeLength>] [-Width <OfficeLength>] [-Height <OfficeLength>] [-Name <string>] [-NameU <string>] [-FillColor <OfficeColor>] [-FillPattern <Int32>] [-StrokeColor <OfficeColor>] [-StrokeWidth <OfficeLength>] [-StrokeDashStyle <OfficeStrokeDashStyle>] [-Rotation <Double>] [-Bold] [-Italic] [-Strikethrough] [-Underline <OfficeTextDecorationStyle>] [-Font <string>] [-Size <OfficeLength>] [-Color <OfficeColor>] [-Alignment <OfficeAlignment>] [-PassThru] [<CommonParameters>]
```

### BuiltIn
```powershell
Add-OfficeVisioStencilShape [-Stencil] <string> [[-Text] <string>] -BuiltIn <OfficeVisioBuiltInStencilCatalog> [-Page <VisioPage>] [-Key <string>] [-Left <OfficeLength>] [-Top <OfficeLength>] [-Width <OfficeLength>] [-Height <OfficeLength>] [-Name <string>] [-NameU <string>] [-FillColor <OfficeColor>] [-FillPattern <Int32>] [-StrokeColor <OfficeColor>] [-StrokeWidth <OfficeLength>] [-StrokeDashStyle <OfficeStrokeDashStyle>] [-Rotation <Double>] [-Bold] [-Italic] [-Strikethrough] [-Underline <OfficeTextDecorationStyle>] [-Font <string>] [-Size <OfficeLength>] [-Color <OfficeColor>] [-Alignment <OfficeAlignment>] [-PassThru] [<CommonParameters>]
```

## DESCRIPTION
Adds a stencil shape to the current Visio page.

## EXAMPLES

### EXAMPLE 1
```powershell
PS> New-OfficeVisio -Path .\StencilFlow.vsdx -UseMastersByDefault {
    Import-OfficeVisioStencilCatalog -BuiltIn Flowchart -Name Flow -Default
    VisioStencilShape -Catalog Flow -Stencil process -Key intake -Text 'Intake' -Left 1in -Top 1in
}
```

Registers a built-in catalog and places a stencil shape on the active page.

### EXAMPLE 2
```powershell
PS> New-OfficeVisio -Path .\Diagrams\Ticket-Triage.vsdx -UseMastersByDefault {
    Import-OfficeVisioStencilCatalog -BuiltIn Flowchart -Name Flow -Default
    VisioStencilShape 'flow.start-end' -Key new -Text 'Ticket raised' -Left 0.5in -Top 2in
    VisioStencilShape 'flow.decision' -Key p1 -Text 'Priority 1?' -Left 3.25in -Top 2in
    VisioStencilShape 'flow.process' -Key page -Text 'Page on-call' -Left 6in -Top 2in
    VisioStencilShape 'flow.process' -Key queue -Text 'Add to queue' -Left 3.25in -Top 4.25in
    VisioConnector -From new -To p1
    VisioConnector -From p1 -To page -Label 'Yes'
    VisioConnector -From p1 -To queue -Label 'No'
}
```

Registers the flowchart catalog as the default, then places stencil shapes by ID.

## PARAMETERS

### -Alignment
Whole-shape horizontal text alignment.

```yaml
Type: OfficeAlignment
Parameter Sets: Catalog, BuiltIn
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
Parameter Sets: Catalog, BuiltIn
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -BuiltIn
Built-in OfficeIMO stencil catalog containing the shape.

```yaml
Type: OfficeVisioBuiltInStencilCatalog
Parameter Sets: BuiltIn
Aliases: None
Possible values: All, BasicShapes, Flowchart, BlockDiagram, Architecture, Network, Infrastructure, Cloud, SecurityIdentity, ContainersKubernetes, DataPlatform, CollaborationBusiness, Swimlane, OrgChart, Timeline, Sequence

Required: True
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Catalog
A stencil catalog object or a name registered in the current Visio block.

```yaml
Type: Object
Parameter Sets: Catalog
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
Parameter Sets: Catalog, BuiltIn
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
Parameter Sets: Catalog, BuiltIn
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
Parameter Sets: Catalog, BuiltIn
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
Parameter Sets: Catalog, BuiltIn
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
Parameter Sets: Catalog, BuiltIn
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
Parameter Sets: Catalog, BuiltIn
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
Parameter Sets: Catalog, BuiltIn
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
Parameter Sets: Catalog, BuiltIn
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
Parameter Sets: Catalog, BuiltIn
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
Parameter Sets: Catalog, BuiltIn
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
Parameter Sets: Catalog, BuiltIn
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
Parameter Sets: Catalog, BuiltIn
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
Parameter Sets: Catalog, BuiltIn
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
Parameter Sets: Catalog, BuiltIn
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Stencil
Stencil id, name, master name, keyword, alias, or tag.

```yaml
Type: String
Parameter Sets: Catalog, BuiltIn
Aliases: None
Possible values:

Required: True
Position: 0
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Strikethrough
Apply one strikethrough line; explicit false clears it.

```yaml
Type: SwitchParameter
Parameter Sets: Catalog, BuiltIn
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
Parameter Sets: Catalog, BuiltIn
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
Parameter Sets: Catalog, BuiltIn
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
Parameter Sets: Catalog, BuiltIn
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Text
Text placed inside the shape. Omit to use the stencil display name.

```yaml
Type: String
Parameter Sets: Catalog, BuiltIn
Aliases: None
Possible values:

Required: False
Position: 1
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Top
Distance from the page's top edge to the shape's top edge. A number means points.

```yaml
Type: OfficeLength
Parameter Sets: Catalog, BuiltIn
Aliases: None
Possible values:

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
Parameter Sets: Catalog, BuiltIn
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
Parameter Sets: Catalog, BuiltIn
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
