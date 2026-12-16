---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# New-OfficeJupyter
## SYNOPSIS
Creates a live Jupyter notebook, or saves the notebook a content block builds. Cells are never run.

## SYNTAX
### Live (Default)
```powershell
New-OfficeJupyter [[-Path] <string>] [-Force] [-WhatIf] [-Confirm] [<CommonParameters>]
```

### Content
```powershell
New-OfficeJupyter [-Path] <string> [-Content] <scriptblock> [-Force] [-PassThru] [-AllowLoss] [-Show] [-WhatIf] [-Confirm] [<CommonParameters>]
```

## DESCRIPTION
Inside the block, Add-OfficeJupyterCell and the other cell commands use the new notebook without -Document.

## EXAMPLES

### EXAMPLE 1
```powershell
New-OfficeJupyter -Path ./lab.ipynb {
    JupyterCell -Kind Markdown -Source '# Lab notes'
    JupyterCell -Kind Code -Language PowerShell -Source 'Get-Date'
}
```


### EXAMPLE 2
```powershell
$notebook = New-OfficeJupyter
$notebook | Add-OfficeJupyterCell -Kind Markdown -Source '# Lab notes'
$notebook | Save-OfficeJupyter -Path ./lab.ipynb
$notebook | Close-OfficeJupyter
```


## PARAMETERS

### -AllowLoss
Explicitly accept reductions reported by the content block's native save.

```yaml
Type: SwitchParameter
Parameter Sets: Content
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Content
Authoring block to complete before the document is atomically saved and closed.

```yaml
Type: ScriptBlock
Parameter Sets: Content
Aliases: None
Possible values:

Required: True
Position: 1
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Force
Replace an existing file. A failed block leaves it unchanged.

```yaml
Type: SwitchParameter
Parameter Sets: Live, Content
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -PassThru
Return the saved FileInfo after a completed content block.

```yaml
Type: SwitchParameter
Parameter Sets: Content
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Path
Optional associated destination for a live document; required when a content block saves a file.

```yaml
Type: String
Parameter Sets: Live, Content
Aliases: FilePath
Possible values:

Required: False
Position: 0
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Show
Open the saved result in its registered application after the content block succeeds.

```yaml
Type: SwitchParameter
Parameter Sets: Content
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

- `OfficeIMO.Jupyter.JupyterDocument`
- `System.IO.FileInfo`

## RELATED LINKS

- None
