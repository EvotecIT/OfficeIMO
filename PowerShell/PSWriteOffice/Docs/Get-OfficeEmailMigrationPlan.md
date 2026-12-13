---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Get-OfficeEmailMigrationPlan
## SYNOPSIS
Plans an offline PST migration to a Thunderbird mailbox bundle without writing files.

## SYNTAX
### Path (Default)
```powershell
Get-OfficeEmailMigrationPlan [-Path] <string> [-OutputDirectory] <string> [-LossPolicy <OfficeLossPolicy>] [-MaxItems <int>] [-Resume] [-CheckpointInterval <int>] [<CommonParameters>]
```

### LiteralPath
```powershell
Get-OfficeEmailMigrationPlan [-OutputDirectory] <string> -LiteralPath <string> [-LossPolicy <OfficeLossPolicy>] [-MaxItems <int>] [-Resume] [-CheckpointInterval <int>] [<CommonParameters>]
```

## DESCRIPTION
CanMigrate reports the outcome of source folder and destination checks. Convert-OfficeEmailStore counts items and enforces MaxItems during migration.

## EXAMPLES

### EXAMPLE 1
```powershell
Get-OfficeEmailMigrationPlan -LiteralPath './Archive[2026].pst' -OutputDirectory ./Migrated
```


## PARAMETERS

### -CheckpointInterval
Number of inspected items between checkpoints.

```yaml
Type: Int32
Parameter Sets: Path, LiteralPath
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -LiteralPath
Exact source PST file path.

```yaml
Type: String
Parameter Sets: LiteralPath
Aliases: PSPath, FullName
Possible values:

Required: True
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -LossPolicy
Fail blocks known loss and is the default. Report publishes the messages with their losses. The result lists up to 256 warnings; the manifest in the output directory holds the loss codes of every message.

```yaml
Type: OfficeLossPolicy
Parameter Sets: Path, LiteralPath
Aliases: None
Possible values: Report, Fail

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -MaxItems
Maximum number of source items to inspect during migration. The default is 1,000,000.
The plan's CanMigrate result covers folder and destination checks. Conversion enforces this limit.
If additional items remain, migration reports loss. Fail prevents publication.
Report can publish a verified bundle of messages written within the limit.

```yaml
Type: Int32
Parameter Sets: Path, LiteralPath
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -OutputDirectory
New migration bundle directory.

```yaml
Type: String
Parameter Sets: Path, LiteralPath
Aliases: None
Possible values:

Required: True
Position: 1
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Path
Source PST file. Wildcards must resolve to one file.

```yaml
Type: String
Parameter Sets: Path
Aliases: None
Possible values:

Required: True
Position: 0
Default value: None
Accept pipeline input: False
Accept wildcard characters: True
```

### -Resume
During planning, checks for a checkpoint or an existing destination directory.
Conversion verifies the retained data and checks that the source, destination, loss policy
and item limit match the original migration.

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

- `None`

## OUTPUTS

- `OfficeIMO.Email.Store.EmailStoreMailboxMigrationPlan`

## RELATED LINKS

- None
