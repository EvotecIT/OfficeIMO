---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Set-OfficeVisioShapeLayout
## SYNOPSIS
Applies OfficeIMO Visio selection layout and layer operations to shapes.

## SYNTAX
### Alignment (Default)
```powershell
Set-OfficeVisioShapeLayout [[-InputObject] <Object>] [-Page <VisioPage>] [-ShapeId <string[]>] [-Layer <string>] [-HorizontalAlignment <OfficeAlignment>] [-VerticalAlignment <VisioVerticalAlignment>] [-Distribute <VisioDistributionAxis>] [-PassThru] [<CommonParameters>]
```

### Grid
```powershell
Set-OfficeVisioShapeLayout [[-InputObject] <Object>] -Grid [-Page <VisioPage>] [-ShapeId <string[]>] [-Layer <string>] [-Columns <int>] [-HorizontalSpacing <OfficeLength>] [-VerticalSpacing <OfficeLength>] [-PreserveFirstShapeCenter] [-NoRouteInternalConnectors] [-PassThru] [<CommonParameters>]
```

### HorizontalStack
```powershell
Set-OfficeVisioShapeLayout [[-InputObject] <Object>] -HorizontalStack [-Page <VisioPage>] [-ShapeId <string[]>] [-Layer <string>] [-HorizontalSpacing <OfficeLength>] [-NoRouteInternalConnectors] [-PassThru] [<CommonParameters>]
```

### VerticalStack
```powershell
Set-OfficeVisioShapeLayout [[-InputObject] <Object>] -VerticalStack [-Page <VisioPage>] [-ShapeId <string[]>] [-Layer <string>] [-VerticalSpacing <OfficeLength>] [-NoRouteInternalConnectors] [-PassThru] [<CommonParameters>]
```

## DESCRIPTION
Applies OfficeIMO Visio selection layout and layer operations to shapes.

## EXAMPLES

### EXAMPLE 1
```powershell
PS> New-OfficeVisio -Path .\Layout.vsdx {
    VisioShape -Key one -Text 'One'
    VisioShape -Key two -Text 'Two'
    Set-OfficeVisioShapeLayout -ShapeId one,two -HorizontalStack -HorizontalSpacing 0.4in
}
```

Resolves keyed shapes and applies a reusable OfficeIMO Visio layout operation.

### EXAMPLE 2
```powershell
PS> $servers = Import-OfficeCsv -Path .\Data\Servers.csv
New-OfficeVisio -Path .\Diagrams\Server-Grid.vsdx {
    foreach ($server in $servers) {
        VisioShape -Key $server.Name -Text $server.Name
    }
    Set-OfficeVisioShapeLayout -ShapeId $servers.Name -Grid -Columns 3 -HorizontalSpacing 0.5in -VerticalSpacing 0.4in
}
```

Places one shape per server, then lays them out in a three-column grid.

## PARAMETERS

### -Columns
Grid column count. Zero lets OfficeIMO choose a near-square grid.

```yaml
Type: Int32
Parameter Sets: Grid
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Distribute
Distribute selected shapes along an axis.

```yaml
Type: VisioDistributionAxis
Parameter Sets: Alignment
Aliases: None
Possible values: Horizontal, Vertical

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Grid
Lay out selected shapes as a grid.

```yaml
Type: SwitchParameter
Parameter Sets: Grid
Aliases: None
Possible values:

Required: True
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -HorizontalAlignment
Horizontal alignment inside the selected shapes' bounds.

```yaml
Type: OfficeAlignment
Parameter Sets: Alignment
Aliases: None
Possible values: Left, Center, Right, Justify, Start, End, Distribute

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -HorizontalSpacing
Horizontal spacing; a number means points for grid/stack layout.

```yaml
Type: OfficeLength
Parameter Sets: Grid, HorizontalStack
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -HorizontalStack
Lay out selected shapes as a horizontal stack.

```yaml
Type: SwitchParameter
Parameter Sets: HorizontalStack
Aliases: None
Possible values:

Required: True
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -InputObject
Shapes, shape selections, or shape keys/ids to arrange.

```yaml
Type: Object
Parameter Sets: Alignment, Grid, HorizontalStack, VerticalStack
Aliases: None
Possible values:

Required: False
Position: 0
Default value: None
Accept pipeline input: True (ByValue)
Accept wildcard characters: False
```

### -Layer
Add selected shapes to this layer.

```yaml
Type: String
Parameter Sets: Alignment, Grid, HorizontalStack, VerticalStack
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -NoRouteInternalConnectors
Do not reroute internal connectors during OfficeIMO relayout.

```yaml
Type: SwitchParameter
Parameter Sets: Grid, HorizontalStack, VerticalStack
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Page
Page that owns the shapes. Optional inside OfficeVisio/VisioPage DSL scopes.

```yaml
Type: VisioPage
Parameter Sets: Alignment, Grid, HorizontalStack, VerticalStack
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -PassThru
Emit arranged shapes.

```yaml
Type: SwitchParameter
Parameter Sets: Alignment, Grid, HorizontalStack, VerticalStack
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -PreserveFirstShapeCenter
Use the first selected shape as the grid origin instead of preserving the selection top-left.

```yaml
Type: SwitchParameter
Parameter Sets: Grid
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -ShapeId
Shape keys or ids to resolve on the target page.

```yaml
Type: String[]
Parameter Sets: Alignment, Grid, HorizontalStack, VerticalStack
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -VerticalAlignment
Vertical alignment inside the selected shapes' bounds.

```yaml
Type: VisioVerticalAlignment
Parameter Sets: Alignment
Aliases: None
Possible values: Bottom, Middle, Top

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -VerticalSpacing
Vertical spacing; a number means points for grid/stack layout.

```yaml
Type: OfficeLength
Parameter Sets: Grid, VerticalStack
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -VerticalStack
Lay out selected shapes as a vertical stack.

```yaml
Type: SwitchParameter
Parameter Sets: VerticalStack
Aliases: None
Possible values:

Required: True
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
