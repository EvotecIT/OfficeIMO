---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# New-OfficeDocumentHierarchyOptions
## SYNOPSIS
Creates discoverable token and hierarchy settings for Read-OfficeDocument -As Hierarchy.

## SYNTAX
### Default (Default)
```powershell
New-OfficeDocumentHierarchyOptions [-MaxTokens <Int32>] [-OverlapTokens <Int32>] [-MaxInputChunks <Int32>] [-MaxOutputChunks <Int32>] [-MaxHierarchyDepth <Int32>] [-MaxContextCharacters <Int32>] [-PreferMarkdown] [-IncludeContextInText] [<CommonParameters>]
```

## DESCRIPTION
Creates discoverable token and hierarchy settings for Read-OfficeDocument -As Hierarchy.

## EXAMPLES

### EXAMPLE 1
```powershell
PS> $options = New-OfficeDocumentHierarchyOptions -MaxTokens 500 -OverlapTokens 50 -IncludeContextInText
Read-OfficeDocument -As Hierarchy -Path .\handbook.pdf -HierarchyOptions $options
```


### EXAMPLE 2
```powershell
PS> $hierarchy = New-OfficeDocumentHierarchyOptions -MaxTokens 800 -OverlapTokens 80 -IncludeContextInText
Read-OfficeDocument -Path .\Policies\*.docx -As Hierarchy -HierarchyOptions $hierarchy
```

Splits every policy into heading-aware chunks with overlap and the heading path included in each chunk's text.

## PARAMETERS

### -IncludeContextInText
Include hierarchy context in chunk text.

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

### -MaxContextCharacters
Maximum heading-context characters retained.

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

### -MaxHierarchyDepth
Maximum heading hierarchy depth.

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

### -MaxInputChunks
Maximum source chunks accepted.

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

### -MaxOutputChunks
Maximum chunks returned.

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

### -MaxTokens
Maximum tokens per output chunk.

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

### -OverlapTokens
Tokens repeated between adjacent chunks.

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

### -PreferMarkdown
Prefer Markdown text where the reader supports it.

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

- `OfficeIMO.Reader.ReaderHierarchicalChunkingOptions`

## RELATED LINKS

- None
