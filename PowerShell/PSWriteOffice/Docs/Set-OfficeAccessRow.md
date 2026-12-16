---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Set-OfficeAccessRow
## SYNOPSIS
Update one row by primary key in an open database. Save the document explicitly.

## SYNTAX
### __AllParameterSets
```powershell
Set-OfficeAccessRow [-InputObject] <psobject> -Key <int> [-Table <AccessTable>] [-PassThru] [<CommonParameters>]
```

## DESCRIPTION
Update one row by primary key in an open database. Save the document explicitly.

## EXAMPLES

### EXAMPLE 1
```powershell
$table | Set-OfficeAccessRow -Key 12 -InputObject @{ DisplayName = 'Ada' }
```


### EXAMPLE 2
```powershell
PS> $table | Set-OfficeAccessRow -Key 42 -InputObject @{ DisplayName = 'Anna' } -PassThru
```

Updates selected fields on a row identified by its integer primary key.

## PARAMETERS

### -InputObject
Changed fields. Omitted values remain untouched and explicit null clears the field.

```yaml
Type: PSObject
Parameter Sets: __AllParameterSets
Aliases: None
Possible values:

Required: True
Position: 0
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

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
