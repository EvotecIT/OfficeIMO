---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Open-OfficeVisio
## SYNOPSIS
Loads an existing .vsdx file as an OfficeIMO.Visio document.

## SYNTAX
### Path (Default)
```powershell
Open-OfficeVisio [-Path] <string> [[-Content] <scriptblock>] [-PassThru] [-Show] [-LoadOptions <VisioLoadOptions>] [-Untrusted] [-WhatIf] [-Confirm] [<CommonParameters>]
```

### LiteralPath
```powershell
Open-OfficeVisio [[-Content] <scriptblock>] -LiteralPath <string> [-PassThru] [-Show] [-LoadOptions <VisioLoadOptions>] [-Untrusted] [-WhatIf] [-Confirm] [<CommonParameters>]
```

## DESCRIPTION
Loads an existing .vsdx file as an OfficeIMO.Visio document.

## EXAMPLES

### EXAMPLE 1
```powershell
PS> $diagram = Open-OfficeVisio -Path .\ServiceMap.vsdx
(Get-OfficeDocumentInfo -Document $diagram -Detailed).Details.ToText()
```

Loads an existing .vsdx file and creates a deterministic inspection snapshot.

### EXAMPLE 2
```powershell
PS> Open-OfficeVisio -Path .\Diagrams\Network.vsdx {
    VisioPage 'DR site' {
        VisioShape -Key fw -Text 'Firewall' -Left 0.5in -Top 2in
        VisioShape -Key core -Text 'Core switch' -Left 3.5in -Top 2in
        VisioShape -Key hosts -Text 'VM hosts' -Left 6.5in -Top 2in
        VisioConnector -From fw -To core
        VisioConnector -From core -To hosts
    }
}
```

Adds a new page to an existing diagram and saves it when the block ends.

## PARAMETERS

### -Content
An optional authoring block; omission returns the live document.

```yaml
Type: ScriptBlock
Parameter Sets: Path, LiteralPath
Aliases: None
Possible values:

Required: False
Position: 1
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -LiteralPath
Exact source path without wildcard expansion.

```yaml
Type: String
Parameter Sets: LiteralPath
Aliases: PSPath, FullName
Possible values:

Required: True
Position: named
Default value: None
Accept pipeline input: True (ByPropertyName)
Accept wildcard characters: False
```

### -LoadOptions
Native load options or a hashtable of their properties, such as MaxInputBytes and Limits.

```yaml
Type: VisioLoadOptions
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
Emit the FileInfo after a completed authoring block.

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
Visio .vsdx path.

```yaml
Type: String
Parameter Sets: Path
Aliases: None
Possible values:

Required: True
Position: 0
Default value: None
Accept pipeline input: True (ByValue)
Accept wildcard characters: False
```

### -Show
Open the saved document after a completed authoring block.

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

### -Untrusted
Loads with the engine's limits for files from outside. Use -LoadOptions instead to set the limits yourself.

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

- `OfficeIMO.Visio.VisioDocument`

## RELATED LINKS

- None
