---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Remove-OfficeAccessRow
## SYNOPSIS
Delete one row by primary key in an open database. Save the document explicitly.

## SYNTAX
### __AllParameterSets
```powershell
Remove-OfficeAccessRow -Key <int> [-Table <AccessTable>] [-PassThru] [-WhatIf] [-Confirm] [<CommonParameters>]
```

## DESCRIPTION
Delete one row by primary key in an open database. Save the document explicitly.

## EXAMPLES

### EXAMPLE 1
```powershell
$table | Remove-OfficeAccessRow -Key 12
```


### EXAMPLE 2
```powershell
$table | Remove-OfficeAccessRow -Key 42 -PassThru
```

Removes a row identified by its integer primary key.

## PARAMETERS

### -Key
Primary key of the existing row.

```yaml
Type: Int32
Parameter Sets: __AllParameterSets
Aliases: None
Possible values:

Required: True
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -PassThru
Return the changed table.

```yaml
Type: SwitchParameter
Parameter Sets: __AllParameterSets
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Table
Local table with an Int32 or AutoNumber primary key.

```yaml
Type: AccessTable
Parameter Sets: __AllParameterSets
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: True (ByValue)
Accept wildcard characters: False
```

### CommonParameters
This cmdlet supports the common parameters: -Debug, -ErrorAction, -ErrorVariable, -InformationAction, -InformationVariable, -OutVariable, -OutBuffer, -PipelineVariable, -Verbose, -WarningAction, and -WarningVariable. For more information, see [about_CommonParameters](http://go.microsoft.com/fwlink/?LinkID=113216).

## INPUTS

- `OfficeIMO.Access.AccessTable`

## OUTPUTS

- `OfficeIMO.Access.AccessTable`

## RELATED LINKS

- None
