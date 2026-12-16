---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Add-OfficeAccessTable
## SYNOPSIS
Adds a table to a newly created native database model.

## SYNTAX
### Document (Default)
```powershell
Add-OfficeAccessTable [-Name] <string> [[-Content] <scriptblock>] [-Document <AccessDocument>] [-PassThru] [<CommonParameters>]
```

## DESCRIPTION
Adds a table to a newly created native database model.

## EXAMPLES

### EXAMPLE 1
```powershell
$table = $database | Add-OfficeAccessTable -Name Contacts -PassThru
```


### EXAMPLE 2
```powershell
PS> New-OfficeAccess -Path .\Data\Orders.accdb -Title 'Orders' {
    AccessTable Customers {
        AccessColumn CustomerId -Type AutoNumber
        AccessColumn Name -MaxLength 100
    }
    AccessTable Orders {
        AccessColumn OrderId -Type AutoNumber -AutoNumberSeed 1000
        AccessColumn CustomerId -Type Int32
        AccessColumn Total -Type Currency
    }
}
```

Creates a customers table and an orders table with their fields.

## PARAMETERS

### -Content
Content block whose AccessColumn and AccessRow commands target the new table.

```yaml
Type: ScriptBlock
Parameter Sets: Document
Aliases: None
Possible values:

Required: False
Position: 1
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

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
Table name.

```yaml
Type: String
Parameter Sets: Document
Aliases: None
Possible values:

Required: True
Position: 0
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -PassThru
Return the created or changed object.

```yaml
Type: SwitchParameter
Parameter Sets: Document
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

- `OfficeIMO.Access.AccessDocument`

## OUTPUTS

- `OfficeIMO.Access.AccessTable`

## RELATED LINKS

- None
