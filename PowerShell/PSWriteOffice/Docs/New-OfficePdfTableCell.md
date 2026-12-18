---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# New-OfficePdfTableCell
## SYNOPSIS
Creates a native PDF cell containing text, images or form fields.

## SYNTAX
### Text (Default)
```powershell
New-OfficePdfTableCell [[-Text] <string>] [-ColumnSpan <int>] [-RowSpan <int>] [-Color <OfficeColor>] [-BackgroundColor <OfficeColor>] [-Size <OfficeLength>] [-Bold] [-Italic] [-Underline <OfficeTextDecorationStyle>] [-Strikethrough] [-Alignment <OfficeAlignment>] [-VerticalAlignment <OfficeTextVerticalAlignment>] [-Link <string>] [-LinkBookmark <string>] [-LinkContents <string>] [-Bookmark <string>] [-NoWrap] [<CommonParameters>]
```

### Content
```powershell
New-OfficePdfTableCell [-Content] <scriptblock> [-ColumnSpan <int>] [-RowSpan <int>] [-Color <OfficeColor>] [-BackgroundColor <OfficeColor>] [-Size <OfficeLength>] [-Alignment <OfficeAlignment>] [-VerticalAlignment <OfficeTextVerticalAlignment>] [-Bookmark <string>] [-NoWrap] [<CommonParameters>]
```

## DESCRIPTION
Creates a native PDF cell containing text, images or form fields.

## EXAMPLES

### EXAMPLE 1
```powershell
New-OfficePdf -Path .\Totals.pdf {
    PdfTable -InputObject @(
        @('Region', 'Q3 (USD m)'),
        @('North', '1.71'),
        @(New-OfficePdfTableCell 'Total 1.71' -ColumnSpan 2 -Bold -Alignment Right)
    )
}
```

Creates a cell that spans two columns of an explicit table row.

### EXAMPLE 2
```powershell
$controls = 'Backups tested', 'Access reviewed', 'Patching current'
New-OfficePdf -Path .\Audit\Q4-Controls.pdf {
    PdfHeading 'Q4 control sign-off'
    $rows = @(, @('Control', 'Done', 'Reviewer'))
    foreach ($control in $controls) {
        $id = $control -replace '\W', ''
        $done = New-OfficePdfTableCell { PdfFormField "$id-Done" -Type CheckBox }
        $reviewer = New-OfficePdfTableCell { PdfFormField "$id-Reviewer" -Type Choice -Option 'Unassigned', 'Ada', 'Grace' -Value 'Unassigned' }
        $rows += , @($control, $done, $reviewer)
    }
    PdfTable -InputObject $rows
}
```

Places check boxes and a reviewer choice field inside table cells so approvers can complete the sheet in any PDF reader.

## PARAMETERS

### -Alignment
Horizontal alignment.

```yaml
Type: OfficeAlignment
Parameter Sets: Text, Content
Aliases: None
Possible values: Left, Center, Right, Justify, Start, End, Distribute

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -BackgroundColor
Cell background color as a color name, hex value or theme role.

```yaml
Type: OfficeColor
Parameter Sets: Text, Content
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Bold
Make the text bold.

```yaml
Type: SwitchParameter
Parameter Sets: Text
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Bookmark
Named destination created at the cell, for links elsewhere in the document.

```yaml
Type: String
Parameter Sets: Text, Content
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Color
Text color as a color name, hex value or theme role.

```yaml
Type: OfficeColor
Parameter Sets: Text, Content
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -ColumnSpan
Number of columns the cell spans; 1 by default.

```yaml
Type: Int32
Parameter Sets: Text, Content
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Content
Block of text-run and form commands that make up the cell.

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

### -Italic
Make the text italic.

```yaml
Type: SwitchParameter
Parameter Sets: Text
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Link
URL the cell links to.

```yaml
Type: String
Parameter Sets: Text
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -LinkBookmark
Named destination in the document the cell links to.

```yaml
Type: String
Parameter Sets: Text
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -LinkContents
Description of the link for assistive technology.

```yaml
Type: String
Parameter Sets: Text
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -NoWrap
Keep the cell text on one line.

```yaml
Type: SwitchParameter
Parameter Sets: Text, Content
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -RowSpan
Number of rows the cell spans; 1 by default.

```yaml
Type: Int32
Parameter Sets: Text, Content
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Size
Font size; numbers are points and explicit units such as 12pt are accepted.

```yaml
Type: OfficeLength
Parameter Sets: Text, Content
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Strikethrough
Strike through the text.

```yaml
Type: SwitchParameter
Parameter Sets: Text
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Text
Cell text.

```yaml
Type: String
Parameter Sets: Text
Aliases: None
Possible values:

Required: False
Position: 0
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Underline
Underline style for the text.

```yaml
Type: OfficeTextDecorationStyle
Parameter Sets: Text
Aliases: None
Possible values: None, Single, Double, Dotted, Dashed, Wavy, Words, Thick, DottedHeavy, DashedHeavy, DashedLong, DashedLongHeavy, DotDash, DotDashHeavy, DotDotDash, DotDotDashHeavy, WavyHeavy, WavyDouble, SingleAccounting, DoubleAccounting

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -VerticalAlignment
Vertical alignment of the content in the cell.

```yaml
Type: OfficeTextVerticalAlignment
Parameter Sets: Text, Content
Aliases: None
Possible values: Top, Center, Bottom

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

- `PSWriteOffice.Services.Table.OfficeTableCellSpec`: Describes a logical table cell that can be rendered by multiple Office table surfaces.

## RELATED LINKS

- None
