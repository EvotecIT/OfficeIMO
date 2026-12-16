---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# New-OfficeIWorkLoadOptions
## SYNOPSIS
Creates native IWorkLoadOptions settings for document operations.

## SYNTAX
### Default (Default)
```powershell
New-OfficeIWorkLoadOptions [-NoSourceRecords] [-MaxInputBytes <Int64>] [-MaxEntryCount <Int32>] [-MaxEntryBytes <Int64>] [-MaxTotalEntryBytes <Int64>] [-MaxTableRows <Int32>] [-MaxTableColumns <Int32>] [-MaxMaterializedCells <Int32>] [-MaxProjectedImageBytes <Int64>] [<CommonParameters>]
```

## DESCRIPTION
Creates native IWorkLoadOptions settings for document operations.

## EXAMPLES

### EXAMPLE 1
```powershell
$options = New-OfficeIWorkLoadOptions
```


### EXAMPLE 2
```powershell
PS> $options = New-OfficeIWorkLoadOptions -NoSourceRecords -MaxInputBytes 52428800 -MaxProjectedImageBytes 20971520
Get-ChildItem -Path .\Inbox -Filter *.key | ForEach-Object { Open-OfficeIWork -LiteralPath $_.FullName -LoadOptions $options }
```

Lower the package limits and drop source records for files from email.

## PARAMETERS

### -MaxEntryBytes
MaxEntryBytes override; omission preserves the native default.

```yaml
Type: Int64
Parameter Sets: Default
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -MaxEntryCount
MaxEntryCount override; omission preserves the native default.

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

### -MaxInputBytes
Largest input file, in bytes; omission keeps the engine default.

```yaml
Type: Int64
Parameter Sets: Default
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -MaxMaterializedCells
MaxMaterializedCells override; omission preserves the native default.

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

### -MaxProjectedImageBytes
MaxProjectedImageBytes override; omission preserves the native default.

```yaml
Type: Int64
Parameter Sets: Default
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -MaxTableColumns
MaxTableColumns override; omission preserves the native default.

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

### -MaxTableRows
MaxTableRows override; omission preserves the native default.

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

### -MaxTotalEntryBytes
MaxTotalEntryBytes override; omission preserves the native default.

```yaml
Type: Int64
Parameter Sets: Default
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -NoSourceRecords
NoSourceRecords override; omission preserves the native default.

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

### CommonParameters
This cmdlet supports the common parameters: -Debug, -ErrorAction, -ErrorVariable, -InformationAction, -InformationVariable, -OutVariable, -OutBuffer, -PipelineVariable, -Verbose, -WarningAction, and -WarningVariable. For more information, see [about_CommonParameters](http://go.microsoft.com/fwlink/?LinkID=113216).

## INPUTS

- `None`

## OUTPUTS

- `OfficeIMO.IWork.IWorkLoadOptions`

## RELATED LINKS

- None
