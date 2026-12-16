---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Get-OfficeWordTableCell
## SYNOPSIS
Gets cells from an OfficeIMO Word table.

## SYNTAX
### Default (Default)
```powershell
Get-OfficeWordTableCell [-Table] <WordTable> [-Row <Int32>] [-Column <Int32>] [<CommonParameters>]
```

## DESCRIPTION
Gets cells from an OfficeIMO Word table.

## EXAMPLES

### EXAMPLE 1
```powershell
PS> $table = Get-OfficeWordTable -Path .\Report.docx | Select-Object -First 1
$cell = $table | Get-OfficeWordTableCell -Row 1 -Column 2
$cell.Paragraphs |
    Select-Object -Property Text
```

Gets a one-based table cell from an OfficeIMO table object and inspects its paragraphs.

### EXAMPLE 2
```powershell
PS> $doc = Open-OfficeWord -Path .\Projects\Northwind-Risks.docx -ReadOnly
$table = Get-OfficeWordTable -Document $doc | Select-Object -First 1
Get-OfficeWordTableCell -Table $table -Row 1 | Select-Object -Property Text
Close-OfficeWord -Document $doc
```

Returns the cells of row 1 so a script can check the column names before importing.

## PARAMETERS

### -Column
Optional one-based column index.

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

### -Row
Optional one-based row index.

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

### -Table
Table to inspect.

```yaml
Type: WordTable
Parameter Sets: Default
Aliases: None
Possible values:

Required: True
Position: 0
Default value: None
Accept pipeline input: True (ByValue)
Accept wildcard characters: False
```

### CommonParameters
This cmdlet supports the common parameters: -Debug, -ErrorAction, -ErrorVariable, -InformationAction, -InformationVariable, -OutVariable, -OutBuffer, -PipelineVariable, -Verbose, -WarningAction, and -WarningVariable. For more information, see [about_CommonParameters](http://go.microsoft.com/fwlink/?LinkID=113216).

## INPUTS

- `OfficeIMO.Word.WordTable`

## OUTPUTS

- `OfficeIMO.Word.WordTableCell`

## RELATED LINKS

- None
