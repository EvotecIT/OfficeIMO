---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Get-OfficeAccessTable
## SYNOPSIS
Lists native table definitions and schema without executing their content.

## SYNTAX
### Document (Default)
```powershell
Get-OfficeAccessTable [[-Name] <string[]>] [-Document <AccessDocument>] [<CommonParameters>]
```

## DESCRIPTION
Lists native table definitions and schema without executing their content.

## EXAMPLES

### EXAMPLE 1
```powershell
$database | Get-OfficeAccessTable | Select-Object Name, RowCount, Columns
```


### EXAMPLE 2
```powershell
PS> $database = Open-OfficeAccess -Path .\Data\Sales.accdb
New-OfficeMarkdown -Path .\Docs\Sales-Schema.md -Force {
    MarkdownHeading 'Sales database schema'
    foreach ($table in Get-OfficeAccessTable -Document $database -Name Customers, Orders) {
        MarkdownHeading $table.Name -Level 2
        MarkdownTable -InputObject ($table.Columns | Select-Object Name, DataType, MaxLength)
    }
}
Close-OfficeAccess -Document $database
```

Writes the fields of two tables to a Markdown page.

## PARAMETERS

### -Document
Live database document.

```yaml
Type: AccessDocument
Parameter Sets: Document
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: True (ByValue)
Accept wildcard characters: False
```

### -Name
Optional table names.

```yaml
Type: String[]
Parameter Sets: Document
Aliases: None
Possible values:

Required: False
Position: 0
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### CommonParameters
This cmdlet supports the common parameters: -Debug, -ErrorAction, -ErrorVariable, -InformationAction, -InformationVariable, -OutVariable, -OutBuffer, -PipelineVariable, -Verbose, -WarningAction, and -WarningVariable. For more information, see [about_CommonParameters](http://go.microsoft.com/fwlink/?LinkID=113216).

## INPUTS

- `OfficeIMO.Access.AccessDocument`

## OUTPUTS

- `OfficeIMO.Access.AccessTable`

## RELATED LINKS

- None
