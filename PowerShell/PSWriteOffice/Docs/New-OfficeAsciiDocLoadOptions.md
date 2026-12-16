---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# New-OfficeAsciiDocLoadOptions
## SYNOPSIS
Creates native AsciiDocLoadOptions settings for document operations.

## SYNTAX
### Default (Default)
```powershell
New-OfficeAsciiDocLoadOptions [-Profile <AsciiDocDocumentProfile>] [-MaxInputLength <Int32>] [-MaxBlockCount <Int32>] [-MaxInlineNestingDepth <Int32>] [-MaxInlineNodeCount <Int32>] [-MaxTableCellCount <Int32>] [-MaxTableColumnCount <Int32>] [-MaxTableSpan <Int32>] [<CommonParameters>]
```

## DESCRIPTION
Creates native AsciiDocLoadOptions settings for document operations.

## EXAMPLES

### EXAMPLE 1
```powershell
$options = New-OfficeAsciiDocLoadOptions
```


### EXAMPLE 2
```powershell
PS> $options = New-OfficeAsciiDocLoadOptions -MaxTableCellCount 100000
Get-ChildItem -Path .\Uploads -Filter *.adoc | ForEach-Object {
    $doc = Open-OfficeAsciiDoc -LiteralPath $_.FullName -LoadOptions $options
    [pscustomobject]@{ File = $_.Name; Diagnostics = $doc.Diagnostics.Count }
}
```

Report parse diagnostics for each file under the same limits.

## PARAMETERS

### -MaxBlockCount
MaxBlockCount override; omission preserves the native default.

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

### -MaxInlineNestingDepth
MaxInlineNestingDepth override; omission preserves the native default.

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

### -MaxInlineNodeCount
MaxInlineNodeCount override; omission preserves the native default.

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

### -MaxTableCellCount
MaxTableCellCount override; omission preserves the native default.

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

### -MaxTableColumnCount
MaxTableColumnCount override; omission preserves the native default.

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

### -MaxTableSpan
MaxTableSpan override; omission preserves the native default.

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
Type: AsciiDocDocumentProfile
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

- `OfficeIMO.AsciiDoc.AsciiDocLoadOptions`

## RELATED LINKS

- None
