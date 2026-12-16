---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Add-OfficeAccessRow
## SYNOPSIS
Appends PowerShell objects or dictionaries using the declared field types.

## SYNTAX
### Table (Default)
```powershell
Add-OfficeAccessRow [-InputObject] <psobject[]> [-Table <AccessTable>] [-Key <Int32>] [-PassThru] [<CommonParameters>]
```

## DESCRIPTION
Appends PowerShell objects or dictionaries using the declared field types.

## EXAMPLES

### EXAMPLE 1
```powershell
$rows | Add-OfficeAccessRow -Table $table
```


### EXAMPLE 2
```powershell
PS> New-OfficeAccess -Path .\Data\Services.accdb -Title 'Service inventory' {
    AccessTable Services {
        AccessColumn Name -MaxLength 128
        AccessColumn DisplayName -MaxLength 255
        AccessColumn Status -MaxLength 20
        Get-Service | Select-Object Name, DisplayName, @{ Name = 'Status'; Expression = { "$($_.Status)" } } | AccessRow
    }
}
```

Defines fields and appends one row per Windows service.

## PARAMETERS

### -InputObject
One row; omitted properties remain absent, and explicit null remains null.

```yaml
Type: PSObject[]
Parameter Sets: Table
Aliases: None
Possible values:

Required: True
Position: 0
Default value: None
Accept pipeline input: True (ByValue)
Accept wildcard characters: False
```

### -Key
Int32 primary key for a row added to a loaded database. Leave the key field out of InputObject.

```yaml
Type: Int32
Parameter Sets: Table
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -PassThru
Return the created or changed object.

```yaml
Type: SwitchParameter
Parameter Sets: Table
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Table
Local destination table. For a loaded table supply Key.

```yaml
Type: AccessTable
Parameter Sets: Table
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

- `System.Management.Automation.PSObject[]`

## OUTPUTS

- `OfficeIMO.Access.AccessTable`

## RELATED LINKS

- None
