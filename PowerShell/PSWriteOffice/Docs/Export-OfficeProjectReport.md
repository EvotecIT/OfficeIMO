---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Export-OfficeProjectReport
## SYNOPSIS
Saves a project view as a PDF, HTML, Word, Excel or PowerPoint report.

## SYNTAX
### View (Default)
```powershell
Export-OfficeProjectReport [-Path] <string> -View <ProjectView> [-NoClobber] [-FailOnLoss] [-ReportVariable <string>] [-PassThru] [-WhatIf] [-Confirm] [<CommonParameters>]
```

## DESCRIPTION
The file extension selects the format. PDF and HTML keep the drawn layout; Word, Excel and PowerPoint reports have editable tables.

## EXAMPLES

### EXAMPLE 1
```powershell
$view = $project | Get-OfficeProjectView -Kind Gantt
$view | Export-OfficeProjectReport -Path ./delivery.pdf
$view | Export-OfficeProjectReport -Path ./delivery.docx
```


### EXAMPLE 2
```powershell
PS> $project = Open-OfficeProject -Path .\Plans\Website.mpp -ReadOnly
$view = Get-OfficeProjectView -Document $project -Kind Gantt
foreach ($file in 'Gantt.pdf', 'Gantt.xlsx', 'Gantt.pptx') {
    Export-OfficeProjectReport -View $view -Path (Join-Path .\Reports $file) -NoClobber -PassThru
}
```

Writes the same Gantt view as PDF, Excel and PowerPoint without replacing existing reports.

## PARAMETERS

### -FailOnLoss
Fail instead of saving when the report leaves project data out. By default the omissions are listed in -ReportVariable.

```yaml
Type: SwitchParameter
Parameter Sets: View
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -NoClobber
Refuse replacement of an existing destination.

```yaml
Type: SwitchParameter
Parameter Sets: View
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -PassThru
Return the saved report file.

```yaml
Type: SwitchParameter
Parameter Sets: View
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Path
PDF, HTML, DOCX, XLSX or PPTX destination filename.

```yaml
Type: String
Parameter Sets: View
Aliases: None
Possible values:

Required: True
Position: 0
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -ReportVariable
Variable that receives the conversion report.

```yaml
Type: String
Parameter Sets: View
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -View
Captured report from Get-OfficeProjectView.

```yaml
Type: ProjectView
Parameter Sets: View
Aliases: None
Possible values:

Required: True
Position: named
Default value: None
Accept pipeline input: True (ByValue)
Accept wildcard characters: False
```

### CommonParameters
This cmdlet supports the common parameters: -Debug, -ErrorAction, -ErrorVariable, -InformationAction, -InformationVariable, -OutVariable, -OutBuffer, -PipelineVariable, -Verbose, -WarningAction, and -WarningVariable. For more information, see [about_CommonParameters](http://go.microsoft.com/fwlink/?LinkID=113216).

## INPUTS

- `OfficeIMO.Project.ProjectView`

## OUTPUTS

- `System.IO.FileInfo`

## RELATED LINKS

- None
