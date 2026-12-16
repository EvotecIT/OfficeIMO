---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Get-OfficeProjectTable
## SYNOPSIS
Returns a project's tasks, resources, assignments and calendars as tables.

## SYNTAX
### Document (Default)
```powershell
Get-OfficeProjectTable [[-Kind] <ProjectDataKind>] [-Document <ProjectDocument>] [-MaxRows <int>] [-MaxCells <int>] [<CommonParameters>]
```

## DESCRIPTION
Use -Kind to get one table as objects. Without it the command returns all four tables, ready for Import-OfficeProjectTable. Tables hold only basic columns. A warning names each kind of data they leave out, such as dependencies or baselines; the result's Report property has the details.

## EXAMPLES

### EXAMPLE 1
```powershell
$project | Get-OfficeProjectTable -Kind Tasks | Export-Csv ./tasks.csv
```


### EXAMPLE 2
```powershell
PS> $project = Open-OfficeProject -Path .\Plans\Website.mpp -ReadOnly
$export = Get-OfficeProjectTable -Document $project
$export.Report.Diagnostics | Select-Object Code, Message
Close-OfficeProject -Document $project
```

Gets all four tables and shows the report.

## PARAMETERS

### -Document
Project document.

```yaml
Type: ProjectDocument
Parameter Sets: Document
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: True (ByValue)
Accept wildcard characters: False
```

### -Kind
Return this table's rows as objects, with one property per column.

```yaml
Type: ProjectDataKind
Parameter Sets: Document
Aliases: None
Possible values: Tasks, Resources, Assignments, Calendars

Required: False
Position: 0
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -MaxCells
Maximum total cells.

```yaml
Type: Int32
Parameter Sets: Document
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -MaxRows
Maximum total rows.

```yaml
Type: Int32
Parameter Sets: Document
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

- `OfficeIMO.Project.ProjectDocument`

## OUTPUTS

- `OfficeIMO.Project.ProjectDataExportResult`
- `System.Management.Automation.PSObject`

## RELATED LINKS

- None
