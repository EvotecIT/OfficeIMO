---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# New-OfficeWordTableCell
## SYNOPSIS
Creates a plain or recorded rich Word cell for explicit table rows.

## SYNTAX
### Text (Default)
```powershell
New-OfficeWordTableCell [[-Text] <string>] [-ColumnSpan <int>] [-RowSpan <int>] [-BackgroundColor <OfficeColor>] [-Alignment <OfficeAlignment>] [-VerticalAlignment <OfficeTextVerticalAlignment>] [-Bold] [-Italic] [-Strikethrough] [-Underline <OfficeTextDecorationStyle>] [-Color <OfficeColor>] [-Font <string>] [-Size <OfficeLength>] [<CommonParameters>]
```

### Content
```powershell
New-OfficeWordTableCell [-Content] <scriptblock> [-ColumnSpan <int>] [-RowSpan <int>] [-BackgroundColor <OfficeColor>] [-Alignment <OfficeAlignment>] [-VerticalAlignment <OfficeTextVerticalAlignment>] [<CommonParameters>]
```

## DESCRIPTION
Creates a plain or recorded rich Word cell for explicit table rows.

## EXAMPLES

### EXAMPLE 1
```powershell
$cell = New-OfficeWordTableCell -Text 'Identity systems' -ColumnSpan 3
```

Creates a cell definition that spans three columns.

### EXAMPLE 2
```powershell
$doc = Open-OfficeWord -Path .\Reports\Q3-Sales.docx
$table = Get-OfficeWordTable -Document $doc | Select-Object -First 1
$total = @(
    New-OfficeWordTableCell -Text 'Total' -ColumnSpan 2 -Bold
    New-OfficeWordTableCell -Text '414,100' -Alignment Right -Bold
)
Add-OfficeWordTableRow -Table $table -InputObject $total
Save-OfficeWord -Document $doc
Close-OfficeWord -Document $doc
```

Builds a bold total row with a spanned label and a right-aligned amount, then appends it to a table.

### EXAMPLE 3
```powershell
$status = New-OfficeWordTableCell -BackgroundColor '#FEE2E2' {
    WordText 'Failed ' -Bold -Color Danger
    WordText '(retry at 02:00)'
}
Add-OfficeWordTableRow -Table $table -InputObject 'Nightly backup', $status
```

Records WordText runs in the cell definition, so one cell can mix plain and colored text.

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

### -Color
Text color as a color name, hex value or theme role.

```yaml
Type: OfficeColor
Parameter Sets: Text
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
Block of WordText commands whose runs make up the cell text.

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

### -Font
Font family name.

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
Parameter Sets: Text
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
