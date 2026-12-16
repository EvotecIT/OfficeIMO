---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Add-OfficeOpenDocumentHeading
## SYNOPSIS
Adds a heading to an OpenDocument text document.

## SYNTAX
### Default (Default)
```powershell
Add-OfficeOpenDocumentHeading [-Text] <string> [-Document <OdtDocument>] [-Level <int>] [-PassThru] [-Bold] [-Italic] [-Strikethrough] [-Underline <OfficeTextDecorationStyle>] [-Font <string>] [-Size <OfficeLength>] [-Color <OfficeColor>] [-Alignment <OfficeAlignment>] [<CommonParameters>]
```

## DESCRIPTION
Adds a heading to an OpenDocument text document.

## EXAMPLES

### EXAMPLE 1
```powershell
PS> Add-OfficeOpenDocumentHeading -Text 'Results' -Level 2
```


### EXAMPLE 2
```powershell
PS> $departments = Import-OfficeCsv -Path .\Data\Departments.csv
New-OfficeOpenDocument -Path .\Reports\Headcount.odt {
    OpenDocumentHeading 'Headcount by department'
    foreach ($department in $departments) {
        OpenDocumentHeading $department.Name -Level 2
        OpenDocumentParagraph "$($department.Headcount) people, $($department.OpenRoles) open roles."
    }
}
```

Adds a level-2 heading and a summary paragraph per department.

## PARAMETERS

### -Alignment
Paragraph horizontal alignment.

```yaml
Type: OfficeAlignment
Parameter Sets: Default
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
Parameter Sets: Default
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Color
Opaque RGB text color, including CSS names and theme roles.

```yaml
Type: OfficeColor
Parameter Sets: Default
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Document
OpenDocument text document. Omit inside New-OfficeOpenDocument -Content.

```yaml
Type: OdtDocument
Parameter Sets: Default
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: True (ByValue)
Accept wildcard characters: False
```

### -Font
Font family.

```yaml
Type: String
Parameter Sets: Default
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
Parameter Sets: Default
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Level
Heading level from 1 through 10.

```yaml
Type: Int32
Parameter Sets: Default
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -PassThru
Emit the created heading paragraph.

```yaml
Type: SwitchParameter
Parameter Sets: Default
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
Parameter Sets: Default
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Strikethrough
Apply strikethrough; explicit false clears it.

```yaml
Type: SwitchParameter
Parameter Sets: Default
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Text
Heading text.

```yaml
Type: String
Parameter Sets: Default
Aliases: None
Possible values:

Required: True
Position: 0
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Underline
Native ODF underline line style.

```yaml
Type: OfficeTextDecorationStyle
Parameter Sets: Default
Aliases: None
Possible values: None, Single, Double, Dotted, Dashed, Wavy, Words, Thick, DottedHeavy, DashedHeavy, DashedLong, DashedLongHeavy, DotDash, DotDashHeavy, DotDotDash, DotDotDashHeavy, WavyHeavy, WavyDouble, SingleAccounting, DoubleAccounting

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### CommonParameters
This cmdlet supports the common parameters: -Debug, -ErrorAction, -ErrorVariable, -InformationAction, -InformationVariable, -OutVariable, -OutBuffer, -PipelineVariable, -Verbose, -WarningAction, and -WarningVariable. For more information, see [about_CommonParameters](http://go.microsoft.com/fwlink/?LinkID=113216).

## INPUTS

- `OfficeIMO.OpenDocument.OdtDocument`

## OUTPUTS

- `OfficeIMO.OpenDocument.OdtParagraph`

## RELATED LINKS

- None
