---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# New-OfficeOneNoteLoadOptions
## SYNOPSIS
Creates native OneNoteLoadOptions settings for reading sections and whole notebooks.

## SYNTAX
### Default (Default)
```powershell
New-OfficeOneNoteLoadOptions [-MaxInputBytes <Int64>] [-MaxObjects <Int32>] [-MaxAssetBytes <Int64>] [-MaxTotalAssetBytes <Int64>] [-NoStrictHeaderValidation] [-NoChecksumValidation] [-NoUnknownData] [-NoSectionContent] [-StopOnSectionError] [-NoSectionGroupRecursion] [-IncludeRecycleBin] [-MaxSectionGroupDepth <Int32>] [-MaxNotebookEntries <Int32>] [<CommonParameters>]
```

## DESCRIPTION
Creates native OneNoteLoadOptions settings for document operations.

## EXAMPLES

### EXAMPLE 1
```powershell
$options = New-OfficeOneNoteLoadOptions
```


### EXAMPLE 2
```powershell
$options = New-OfficeOneNoteLoadOptions -MaxAssetBytes 20971520 -MaxTotalAssetBytes 209715200
Open-OfficeOneNote -Path \\files\Team\Notebook\Meetings.one -LoadOptions $options
```

Cap embedded asset sizes when reading sections from a shared drive.

### EXAMPLE 3
```powershell
$options = New-OfficeOneNoteLoadOptions -StopOnSectionError -IncludeRecycleBin -MaxObjects 2000000
Open-OfficeOneNote -Path .\Notebooks\Operations -LoadOptions $options
```

Stop at the first unreadable section and include the recycle bin.

## PARAMETERS

### -IncludeRecycleBin
IncludeRecycleBin override; omission preserves the native default.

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

### -MaxAssetBytes
MaxAssetBytes override; omission preserves the native default.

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

### -MaxInputBytes
MaxInputBytes override; omission preserves the native default.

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

### -MaxNotebookEntries
MaxNotebookEntries override; omission preserves the native default.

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

### -MaxObjects
MaxObjects override; omission preserves the native default.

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

### -MaxSectionGroupDepth
MaxSectionGroupDepth override; omission preserves the native default.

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

### -MaxTotalAssetBytes
MaxTotalAssetBytes override; omission preserves the native default.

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

### -NoChecksumValidation
NoChecksumValidation override; omission preserves the native default.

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

### -NoSectionContent
NoSectionContent override; omission preserves the native default.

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

### -NoSectionGroupRecursion
NoSectionGroupRecursion override; omission preserves the native default.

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

### -NoStrictHeaderValidation
NoStrictHeaderValidation override; omission preserves the native default.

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

### -NoUnknownData
NoUnknownData override; omission preserves the native default.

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

### -StopOnSectionError
StopOnSectionError override; omission preserves the native default.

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

- `OfficeIMO.OneNote.OneNoteLoadOptions`

## RELATED LINKS

- None
