---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# New-OfficePdfRedactionArea
## SYNOPSIS
Creates a redaction area for Remove-OfficePdfContent and Get-OfficePdfRedactionPlan -Area.

## SYNTAX
### Default (Default)
```powershell
New-OfficePdfRedactionArea [-Page] <int> -X <OfficeLength> -Y <OfficeLength> -Width <OfficeLength> -Height <OfficeLength> [-Label <string>] [<CommonParameters>]
```

## DESCRIPTION
Creates a redaction area for Remove-OfficePdfContent and Get-OfficePdfRedactionPlan -Area.

## EXAMPLES

### EXAMPLE 1
```powershell
$area = New-OfficePdfRedactionArea -Page 1 -X 2cm -Y 3cm -Width 8cm -Height 2cm -Label 'Signature'
Remove-OfficePdfContent -Path .\Contracts\Signed.pdf -OutputPath .\Contracts\Signed-Redacted.pdf -Area $area
```


### EXAMPLE 2
```powershell
$areas = Import-Csv -Path .\Redaction\Statement-Areas.csv | ForEach-Object {
    New-OfficePdfRedactionArea -Page $_.Page -X $_.X -Y $_.Y -Width $_.Width -Height $_.Height -Label $_.Label
}
Get-OfficePdfRedactionPlan -Path .\Statements\Statement-2026-09.pdf -Area $areas
Remove-OfficePdfContent -Path .\Statements\Statement-2026-09.pdf -OutputPath .\Statements\Statement-2026-09-Redacted.pdf -Area $areas
```

Build the areas from a CSV of coordinates, review the plan, then apply it.

## PARAMETERS

### -Height
Area height.

```yaml
Type: OfficeLength
Parameter Sets: Default
Aliases: None
Possible values:

Required: True
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Label
Label that identifies the area in redaction plans and results. It is not drawn on the page.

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

### -Page
One-based page of the area.

```yaml
Type: Int32
Parameter Sets: Default
Aliases: None
Possible values:

Required: True
Position: 0
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Width
Area width.

```yaml
Type: OfficeLength
Parameter Sets: Default
Aliases: None
Possible values:

Required: True
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -X
X coordinate of the area's left edge in native PDF page space. When the page box does not start at 0, add its left offset.

```yaml
Type: OfficeLength
Parameter Sets: Default
Aliases: None
Possible values:

Required: True
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Y
Y coordinate of the area's bottom edge in native PDF page space. When the page box does not start at 0, add its bottom offset.

```yaml
Type: OfficeLength
Parameter Sets: Default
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

- `None`

## OUTPUTS

- `OfficeIMO.Pdf.PdfRedactionArea`

## RELATED LINKS

- None
