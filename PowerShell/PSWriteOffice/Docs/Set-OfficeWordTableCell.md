---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Set-OfficeWordTableCell
## SYNOPSIS
Updates a Word table cell's text, content, geometry, spans and layout flags.

## SYNTAX
### Context (Default)
```powershell
Set-OfficeWordTableCell [[-Content] <scriptblock>] -Row <int> -Column <int> [-Text <string>] [-MarginTop <OfficeLength>] [-MarginBottom <OfficeLength>] [-MarginLeft <OfficeLength>] [-MarginRight <OfficeLength>] [-BackgroundColor <OfficeColor>] [-ShadingPattern <WordShadingPattern>] [-Width <OfficeLength>] [-TextDirection <WordTextDirection>] [-NoWrap] [-FitText] [-ColumnSpan <Int32>] [-RowSpan <Int32>] [-SplitHorizontal <Int32>] [-SplitVertical <Int32>] [-CopyParagraphs] [-PassThru] [-WidthPercent <Double>] [<CommonParameters>]
```

### Cell
```powershell
Set-OfficeWordTableCell [[-Content] <scriptblock>] -Cell <WordTableCell> [-Text <string>] [-MarginTop <OfficeLength>] [-MarginBottom <OfficeLength>] [-MarginLeft <OfficeLength>] [-MarginRight <OfficeLength>] [-BackgroundColor <OfficeColor>] [-ShadingPattern <WordShadingPattern>] [-Width <OfficeLength>] [-TextDirection <WordTextDirection>] [-NoWrap] [-FitText] [-ColumnSpan <Int32>] [-RowSpan <Int32>] [-SplitHorizontal <Int32>] [-SplitVertical <Int32>] [-CopyParagraphs] [-PassThru] [-WidthPercent <Double>] [<CommonParameters>]
```

### Table
```powershell
Set-OfficeWordTableCell [[-Content] <scriptblock>] -Table <WordTable> -Row <int> -Column <int> [-Text <string>] [-MarginTop <OfficeLength>] [-MarginBottom <OfficeLength>] [-MarginLeft <OfficeLength>] [-MarginRight <OfficeLength>] [-BackgroundColor <OfficeColor>] [-ShadingPattern <WordShadingPattern>] [-Width <OfficeLength>] [-TextDirection <WordTextDirection>] [-NoWrap] [-FitText] [-ColumnSpan <Int32>] [-RowSpan <Int32>] [-SplitHorizontal <Int32>] [-SplitVertical <Int32>] [-CopyParagraphs] [-PassThru] [-WidthPercent <Double>] [<CommonParameters>]
```

## DESCRIPTION
Select the cell by passing it, by -Table with one-based -Row and -Column, or by -Row and -Column inside WordTable.
A Content block runs inside the cell, so paragraphs, lists, images and nested tables are added to it.

## EXAMPLES

### EXAMPLE 1
```powershell
WordTable -InputObject $Rows { WordTableCell -Row 2 -Column 1 { WordParagraph { WordText 'Details' } } }
```

Targets the cell in the second row and first column and writes text inside it.

### EXAMPLE 2
```powershell
Set-OfficeWordTableCell -Table $table -Row 1 -Column 1 -ColumnSpan 3 -Text 'Quarter totals' -BackgroundColor '#dbe8ff'
```


## PARAMETERS

### -BackgroundColor
Cell background color as a color name, hex value or theme role.

```yaml
Type: OfficeColor
Parameter Sets: Context, Cell, Table
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Cell
Cell to update.

```yaml
Type: WordTableCell
Parameter Sets: Cell
Aliases: None
Possible values:

Required: True
Position: named
Default value: None
Accept pipeline input: True (ByValue)
Accept wildcard characters: False
```

### -Column
One-based column of the cell.

```yaml
Type: Int32
Parameter Sets: Context, Table
Aliases: None
Possible values:

Required: True
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -ColumnSpan
Number of columns the cell spans, counting itself; following cells in the row merge into it.

```yaml
Type: Int32
Parameter Sets: Context, Cell, Table
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Content
DSL content executed inside the cell, after Text is written.

```yaml
Type: ScriptBlock
Parameter Sets: Context, Cell, Table
Aliases: None
Possible values:

Required: False
Position: 0
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -CopyParagraphs
Keep the paragraphs of the merged cells in the remaining cell.

```yaml
Type: SwitchParameter
Parameter Sets: Context, Cell, Table
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -FitText
Shrink the text to fit the cell width.

```yaml
Type: SwitchParameter
Parameter Sets: Context, Cell, Table
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -MarginBottom
Bottom cell margin.

```yaml
Type: OfficeLength
Parameter Sets: Context, Cell, Table
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -MarginLeft
Left cell margin.

```yaml
Type: OfficeLength
Parameter Sets: Context, Cell, Table
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -MarginRight
Right cell margin.

```yaml
Type: OfficeLength
Parameter Sets: Context, Cell, Table
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -MarginTop
Top cell margin.

```yaml
Type: OfficeLength
Parameter Sets: Context, Cell, Table
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -NoWrap
Keep the cell text on one line; -NoWrap:$false turns wrapping back on.

```yaml
Type: SwitchParameter
Parameter Sets: Context, Cell, Table
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -PassThru
Return the edited cell.

```yaml
Type: SwitchParameter
Parameter Sets: Context, Cell, Table
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Row
One-based row of the cell.

```yaml
Type: Int32
Parameter Sets: Context, Table
Aliases: None
Possible values:

Required: True
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -RowSpan
Number of rows the cell spans, counting itself; the cells below merge into it.

```yaml
Type: Int32
Parameter Sets: Context, Cell, Table
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -ShadingPattern
Shading pattern of the cell background.

```yaml
Type: WordShadingPattern
Parameter Sets: Context, Cell, Table
Aliases: None
Possible values: Nil, Clear, Solid, HorizontalStripe, VerticalStripe, ReverseDiagonalStripe, DiagonalStripe, HorizontalCross, DiagonalCross, ThinHorizontalStripe, ThinVerticalStripe, ThinReverseDiagonalStripe, ThinDiagonalStripe, ThinHorizontalCross, ThinDiagonalCross, Percent5, Percent10, Percent12, Percent15, Percent20, Percent25, Percent30, Percent35, Percent37, Percent40, Percent45, Percent50, Percent55, Percent60, Percent62, Percent65, Percent70, Percent75, Percent80, Percent85, Percent87, Percent90, Percent95

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -SplitHorizontal
Undo a horizontal merge: restore the columns of this cell and this many following cells. No new cells are created.

```yaml
Type: Int32
Parameter Sets: Context, Cell, Table
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -SplitVertical
Undo a vertical merge: restore the rows of this cell and the cells at the same position in this many following rows. No new cells are created.

```yaml
Type: Int32
Parameter Sets: Context, Cell, Table
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Table
Table that holds the cell; omission inside WordTable uses the current table.

```yaml
Type: WordTable
Parameter Sets: Table
Aliases: None
Possible values:

Required: True
Position: named
Default value: None
Accept pipeline input: True (ByValue)
Accept wildcard characters: False
```

### -Text
Text that replaces the cell's paragraphs.

```yaml
Type: String
Parameter Sets: Context, Cell, Table
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -TextDirection
Direction of the text in the cell.

```yaml
Type: WordTextDirection
Parameter Sets: Context, Cell, Table
Aliases: None
Possible values: LeftToRightTopToBottom, LeftToRightTopToBottom2010, TopToBottomRightToLeft, TopToBottomRightToLeft2010, BottomToTopLeftToRight, BottomToTopLeftToRight2010, LeftToRightTopToBottomRotated, LeftToRightTopToBottomRotated2010, TopToBottomRightToLeftRotated, TopToBottomRightToLeftRotated2010, TopToBottomLeftToRightRotated, TopToBottomLeftToRightRotated2010

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Width
Cell width.

```yaml
Type: OfficeLength
Parameter Sets: Context, Cell, Table
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -WidthPercent
Cell width as a percentage of the table width; can't be combined with -Width.

```yaml
Type: Double
Parameter Sets: Context, Cell, Table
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

- `OfficeIMO.Word.WordTableCell`

## OUTPUTS

- `OfficeIMO.Word.WordTableCell`

## RELATED LINKS

- None
