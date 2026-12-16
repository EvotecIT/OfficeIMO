---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# New-OfficeLatexLoadOptions
## SYNOPSIS
Creates native LatexLoadOptions settings for document operations.

## SYNTAX
### Default (Default)
```powershell
New-OfficeLatexLoadOptions [-Profile <LatexDocumentProfile>] [-MacroExpansion <LatexMacroExpansion>] [-MaxInputLength <Int32>] [-MaxInputBytes <Int64>] [-MaxTokenCount <Int32>] [-MaxNestingDepth <Int32>] [-MaxExpansionDepth <Int32>] [-MaxExpansionLength <Int32>] [-MaxExpansionInputLength <Int32>] [-MaxExpansionTokenCount <Int32>] [<CommonParameters>]
```

## DESCRIPTION
Creates native LatexLoadOptions settings for document operations.

## EXAMPLES

### EXAMPLE 1
```powershell
$options = New-OfficeLatexLoadOptions
```


### EXAMPLE 2
```powershell
PS> $options = New-OfficeLatexLoadOptions -MaxTokenCount 500000 -MaxExpansionDepth 8
Open-OfficeLatex -Path .\Submissions\abstract.tex -LoadOptions $options
```

Cap tokens and expansion for files submitted through a portal.

## PARAMETERS

### -MacroExpansion
MacroExpansion override; omission preserves the native default.

```yaml
Type: LatexMacroExpansion
Parameter Sets: Default
Aliases: None
Possible values: None, SafeSimpleDefinitions

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -MaxExpansionDepth
MaxExpansionDepth override; omission preserves the native default.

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

### -MaxExpansionInputLength
MaxExpansionInputLength override; omission preserves the native default.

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

### -MaxExpansionLength
MaxExpansionLength override; omission preserves the native default.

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

### -MaxExpansionTokenCount
MaxExpansionTokenCount override; omission preserves the native default.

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

### -MaxInputLength
MaxInputLength override; omission preserves the native default.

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

### -MaxNestingDepth
MaxNestingDepth override; omission preserves the native default.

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

### -MaxTokenCount
MaxTokenCount override; omission preserves the native default.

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

### -Profile
Profile override; omission preserves the native default.

```yaml
Type: LatexDocumentProfile
Parameter Sets: Default
Aliases: None
Possible values: OfficeIMO, PreserveOnly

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

- `OfficeIMO.Latex.LatexLoadOptions`

## RELATED LINKS

- None
