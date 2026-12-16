---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Open-OfficeJupyter
## SYNOPSIS
Opens a Jupyter notebook or imports a saved notebook source into the editable model; a content block on a .ipynb file saves it when the block ends.

## SYNTAX
### Path (Default)
```powershell
Open-OfficeJupyter [-Path] <string> [[-Content] <scriptblock>] [-PassThru] [-AllowLoss] [-Show] [-Format <JupyterImportFormat>] [-CompanionPath <string>] [-DeepnoteNotebookId <string>] [-ScriptLanguage <string>] [-LoadOptions <JupyterLoadOptions>] [-FailOnLoss] [-WhatIf] [-Confirm] [<CommonParameters>]
```

### LiteralPath
```powershell
Open-OfficeJupyter [[-Content] <scriptblock>] -LiteralPath <string> [-PassThru] [-AllowLoss] [-Show] [-Format <JupyterImportFormat>] [-CompanionPath <string>] [-DeepnoteNotebookId <string>] [-ScriptLanguage <string>] [-LoadOptions <JupyterLoadOptions>] [-FailOnLoss] [-WhatIf] [-Confirm] [<CommonParameters>]
```

## DESCRIPTION
Notebook cells remain inert. Close the returned document after using its source-backed values. Imported sources require an explicit .ipynb destination when saving, so they open without a content block.

## EXAMPLES

### EXAMPLE 1
```powershell
$notebook = Open-OfficeJupyter -LiteralPath ./lab.ipynb
$notebook | Get-OfficeJupyterCell -Kind Code
$notebook | Close-OfficeJupyter
```


### EXAMPLE 2
```powershell
Open-OfficeJupyter -Path ./lab.ipynb {
    JupyterCell -Kind Markdown -Source 'Reviewed.'
}
```


### EXAMPLE 3
```powershell
Open-OfficeJupyter -LiteralPath ./lab.py -Format JupytextPercent -CompanionPath ./lab.ipynb -FailOnLoss
```


## PARAMETERS

### -AllowLoss
Accept loss reported when the editing block's notebook is saved.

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

### -CompanionPath
Literal path to a Jupyter notebook whose saved outputs may be matched to a Jupytext script.

```yaml
Type: String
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
An optional editing block for a .ipynb file; the notebook is saved when it ends. Omission returns the live notebook.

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

### -DeepnoteNotebookId
Exact notebook identifier within a Deepnote project.

```yaml
Type: String
Parameter Sets: Path, LiteralPath
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -FailOnLoss
Reject source findings that describe fidelity loss.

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

### -Format
Explicit import profile for ambiguous source extensions. Omission uses native .ipynb or an unambiguous import extension.

```yaml
Type: JupyterImportFormat
Parameter Sets: Path, LiteralPath
Aliases: None
Possible values: PolyglotDib, JupytextPercent, Quarto, MySTMarkdown, RMarkdown, RNotebookHtml, Deepnote, Zeppelin, PowerShellScript

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -LiteralPath
Literal notebook path, including FileInfo.FullName or provider PSPath from a pipeline.

```yaml
Type: String
Parameter Sets: LiteralPath
Aliases: FullName, PSPath
Possible values:

Required: True
Position: named
Default value: None
Accept pipeline input: True (ByPropertyName)
Accept wildcard characters: False
```

### -LoadOptions
Resource limits for the input and companion files. Accepts a hashtable. RequireValidStructure checks native and companion notebook structure for nbformat 4 only.

```yaml
Type: JupyterLoadOptions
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
Return the saved file after a completed editing block.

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
Notebook path with FileSystem wildcard expansion.

```yaml
Type: String
Parameter Sets: Path
Aliases: None
Possible values:

Required: True
Position: 0
Default value: None
Accept pipeline input: True (ByValue)
Accept wildcard characters: True
```

### -ScriptLanguage
Optional language override for Jupytext percent comment markers.

```yaml
Type: String
Parameter Sets: Path, LiteralPath
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Show
Open the saved file after a completed editing block.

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

- `System.String`: A path string binds to Path and accepts FileSystem wildcards.
- `System.IO.FileInfo`: A file from Get-Item supplies FullName to LiteralPath.

## OUTPUTS

- `OfficeIMO.Jupyter.JupyterDocument`
- `System.IO.FileInfo`

## RELATED LINKS

- None
