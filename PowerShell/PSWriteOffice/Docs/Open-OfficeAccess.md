---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Open-OfficeAccess
## SYNOPSIS
Opens an Access database without running its queries, macros, VBA or linked connections.

## SYNTAX
### Path (Default)
```powershell
Open-OfficeAccess [-Path] <string> [[-Content] <scriptblock>] [-PassThru] [-AllowLoss] [-ReadOnly] [-Table <string[]>] [-LoadOptions <AccessLoadOptions>] [-Untrusted] [-WhatIf] [-Confirm] [<CommonParameters>]
```

### LiteralPath
```powershell
Open-OfficeAccess [[-Content] <scriptblock>] -LiteralPath <string> [-PassThru] [-AllowLoss] [-ReadOnly] [-Table <string[]>] [-LoadOptions <AccessLoadOptions>] [-Untrusted] [-WhatIf] [-Confirm] [<CommonParameters>]
```

## DESCRIPTION
Reads a native database without running queries, macros, or linked connections.

## EXAMPLES

### EXAMPLE 1
```powershell
Open-OfficeAccess -Path ./contacts.accdb {
    Get-OfficeAccessTable Contacts | Set-OfficeAccessRow -Key 12 -InputObject @{ DisplayName = 'Ada' }
}
```


### EXAMPLE 2
```powershell
Open-OfficeAccess -Path ./contacts.accdb -ReadOnly -Table Contacts | Get-OfficeAccessRow -Table Contacts
```


## PARAMETERS

### -AllowLoss
Accept reductions reported when the block's changes are saved.

```yaml
Type: SwitchParameter
Parameter Sets: Path, LiteralPath
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Content
Block that edits the database. The file is saved and closed when the block completes; without a block the open database is returned.

```yaml
Type: ScriptBlock
Parameter Sets: Path, LiteralPath
Aliases: None
Possible values:

Required: False
Position: 0
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -LiteralPath
Exact input path without wildcard expansion.

```yaml
Type: String
Parameter Sets: LiteralPath
Aliases: PSPath, FullName
Possible values:

Required: True
Position: named
Default value: None
Accept pipeline input: True (ByValue, ByPropertyName)
Accept wildcard characters: False
```

### -LoadOptions
Native load options or a hashtable of their properties, such as MaxInputBytes, MaxRows and MaxPages.

```yaml
Type: AccessLoadOptions
Parameter Sets: Path, LiteralPath
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -PassThru
Return the saved FileInfo after the block completes.

```yaml
Type: SwitchParameter
Parameter Sets: Path, LiteralPath
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Path
Literal database filename.

```yaml
Type: String
Parameter Sets: Path
Aliases: None
Possible values:

Required: True
Position: 0
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -ReadOnly
Open without allowing edits.

```yaml
Type: SwitchParameter
Parameter Sets: Path, LiteralPath
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Table
Names of the user tables to read. Requires ReadOnly, because editing needs the complete database.

```yaml
Type: String[]
Parameter Sets: Path, LiteralPath
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Untrusted
Loads with the engine's limits for databases from outside. These open read-only. Use -LoadOptions instead to set the limits yourself.

```yaml
Type: SwitchParameter
Parameter Sets: Path, LiteralPath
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

- `System.String`

## OUTPUTS

- `OfficeIMO.Access.AccessDocument`
- `System.IO.FileInfo`

## RELATED LINKS

- None
