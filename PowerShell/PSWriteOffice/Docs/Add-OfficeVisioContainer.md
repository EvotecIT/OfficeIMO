---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Add-OfficeVisioContainer
## SYNOPSIS
Creates an OfficeIMO-authored Visio-native container around existing shapes.

## SYNTAX
### Page (Default)
```powershell
Add-OfficeVisioContainer [[-InputObject] <Object>] -Key <string> [-Page <VisioPage>] [-ShapeId <string[]>] [-Text <string>] [-Margin <OfficeLength>] [-HeadingHeight <OfficeLength>] [-FillColor <OfficeColor>] [-StrokeColor <OfficeColor>] [-StrokeWidth <OfficeLength>] [-ContainerStyle <Int32>] [-HeadingStyle <Int32>] [-Locked] [-NoAutoResize] [-NoHighlight] [-NoRibbon] [-Bold] [-Italic] [-Strikethrough] [-Underline <OfficeTextDecorationStyle>] [-Font <string>] [-Size <OfficeLength>] [-Color <OfficeColor>] [-Alignment <OfficeAlignment>] [-PassThru] [<CommonParameters>]
```

## DESCRIPTION
Creates an OfficeIMO-authored Visio-native container around existing shapes.

## EXAMPLES

### EXAMPLE 1
```powershell
PS> New-OfficeVisio -Path .\Architecture.vsdx {
    VisioShape -Key api -Text 'API' -Left 2in -Top 1in
    VisioShape -Key worker -Text 'Worker' -Left 4in -Top 1in
    VisioContainer -Key app -Text 'Application tier' -ShapeId api,worker -FillColor '#F8FAFC'
}
```

Creates a native Visio container around previously keyed shapes.

### EXAMPLE 2
```powershell
PS> New-OfficeVisio -Path .\Diagrams\Zones.vsdx {
    VisioShape -Key proxy -Text 'Reverse proxy' -Left 1in -Top 1.5in
    VisioShape -Key waf -Text 'WAF' -Left 1in -Top 3in
    VisioShape -Key app -Text 'App servers' -Left 4.5in -Top 1.5in
    VisioShape -Key sql -Text 'SQL cluster' -Left 4.5in -Top 3in
    VisioContainer -Key dmz -Text 'DMZ' -ShapeId proxy, waf
    VisioContainer -Key internal -Text 'Internal network' -ShapeId app, sql -Margin 0.3in
    VisioConnector -From proxy -To app
}
```

Puts the shapes of each zone into their own container and connects across zones.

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

### -ContainerStyle
Native Visio container gallery identifier. Zero selects the default/no explicit gallery style.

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

### -FillColor
Container fill color.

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

### -HeadingHeight
Additional heading height as a physical length; a number means points.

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

### -HeadingStyle
Native Visio heading gallery identifier. Zero disables the heading style.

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

### -InputObject
Shapes, shape selections, or shape keys/ids to include in the container.

```yaml
Type: Object
Parameter Sets: Page
Aliases: None
Possible values:

Required: False
Position: 0
Default value: None
Accept pipeline input: True (ByValue)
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
Container shape identifier.

```yaml
Type: String
Parameter Sets: Page
Aliases: None
Possible values:

Required: True
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Locked
Lock the generated container.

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

### -Margin
Outer margin around member shapes as a physical length; a number means points.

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

### -NoAutoResize
Disable Visio container auto resize metadata.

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

### -NoHighlight
Suppress Visio selection highlighting metadata.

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

### -NoRibbon
Suppress Visio container ribbon metadata.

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

### -Page
Page that owns the member shapes. Optional inside OfficeVisio/VisioPage DSL scopes.

```yaml
Type: VisioPage
Parameter Sets: Page
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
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

### -ShapeId
Shape keys or ids to include in the container.

```yaml
Type: String[]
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
Container outline color.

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

### -StrokeWidth
Container outline width as a physical length; a number means points.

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
Container heading text.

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

### CommonParameters
This cmdlet supports the common parameters: -Debug, -ErrorAction, -ErrorVariable, -InformationAction, -InformationVariable, -OutVariable, -OutBuffer, -PipelineVariable, -Verbose, -WarningAction, and -WarningVariable. For more information, see [about_CommonParameters](http://go.microsoft.com/fwlink/?LinkID=113216).

## INPUTS

- `System.Object`

## OUTPUTS

- `OfficeIMO.Visio.VisioShape`

## RELATED LINKS

- None
