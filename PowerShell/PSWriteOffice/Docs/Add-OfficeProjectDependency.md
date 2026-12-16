---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Add-OfficeProjectDependency
## SYNOPSIS
Adds a finish-to-start relationship between two tasks.

## SYNTAX
### Document (Default)
```powershell
Add-OfficeProjectDependency [-Predecessor] <OfficeProjectTaskSelector> [-Successor] <OfficeProjectTaskSelector> [-Document <ProjectDocument>] [-Type <ProjectDependencyType>] [-LagDays <decimal>] [-PassThru] [<CommonParameters>]
```

## DESCRIPTION
Adds a finish-to-start relationship between two tasks.

## EXAMPLES

### EXAMPLE 1
```powershell
$project | Add-OfficeProjectDependency -Predecessor 1 -Successor 2
```


### EXAMPLE 2
```powershell
PS> New-OfficeProject -Path .\Plans\Release.mpp -Name 'Release 2.4' -StartDate '2026-11-02' {
    $build = Add-OfficeProjectTask 'Build' -DurationDays 5 -PassThru
    $docs = Add-OfficeProjectTask 'Write release notes' -DurationDays 3 -PassThru
    $test = Add-OfficeProjectTask 'Regression test' -DurationDays 3 -PassThru
    $ship = Add-OfficeProjectTask 'Release' -DurationDays 0 -PassThru
    Add-OfficeProjectDependency -Predecessor $build -Successor $docs -Type StartToStart -LagDays 2
    Add-OfficeProjectDependency -Predecessor $build -Successor $test
    Add-OfficeProjectDependency -Predecessor $test -Successor $ship -LagDays 1
}
```

Starts documentation two days after the build starts and waits one day after testing before release.

## PARAMETERS

### -Document
Project to inspect or change.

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

### -LagDays
Working-day delay; negative values represent lead time.

```yaml
Type: Decimal
Parameter Sets: Document
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -PassThru
Return the created or changed object.

```yaml
Type: SwitchParameter
Parameter Sets: Document
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Predecessor
Predecessor task UID.

```yaml
Type: OfficeProjectTaskSelector
Parameter Sets: Document
Aliases: None
Possible values:

Required: True
Position: 0
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Successor
Successor task UID.

```yaml
Type: OfficeProjectTaskSelector
Parameter Sets: Document
Aliases: None
Possible values:

Required: True
Position: 1
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Type
Dependency relationship.

```yaml
Type: ProjectDependencyType
Parameter Sets: Document
Aliases: None
Possible values: FinishToFinish, FinishToStart, StartToFinish, StartToStart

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

- `OfficeIMO.Project.ProjectDependency`

## RELATED LINKS

- None
