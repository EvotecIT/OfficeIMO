---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Get-OfficeAccessRow
## SYNOPSIS
Streams native or modeled table rows as PowerShell objects.

## SYNTAX
### Document (Default)
```powershell
Get-OfficeAccessRow [-Table] <Object> [-Document <AccessDocument>] [-MaxRows <long>] [<CommonParameters>]
```

### Table
```powershell
Get-OfficeAccessRow -Table <Object> [-MaxRows <long>] [<CommonParameters>]
```

## DESCRIPTION
Streams native or modeled table rows as PowerShell objects.

## EXAMPLES

### EXAMPLE 1
```powershell
$database | Get-OfficeAccessRow -Table Contacts | Export-Csv ./contacts.csv -NoTypeInformation
```


### EXAMPLE 2
```powershell
PS> $database = Open-OfficeAccess -Path .\Data\Sales.accdb
Get-OfficeAccessRow -Document $database -Table Orders -MaxRows 1000 |
    Sort-Object Total -Descending |
    Select-Object -First 10 OrderId, CustomerId, Total
```

Reads the first 1000 orders and shows the biggest ones.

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

### -MaxRows
Maximum rows emitted; a partial result produces a warning.

```yaml
Type: Int64
Parameter Sets: Document, Table
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Table
Table to read: its name, or the table itself, for example from Get-OfficeAccessTable.

```yaml
Type: Object
Parameter Sets: Document, Table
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

- `OfficeIMO.Access.AccessDocument`

## OUTPUTS

- `System.Management.Automation.PSObject`

## RELATED LINKS

- None
