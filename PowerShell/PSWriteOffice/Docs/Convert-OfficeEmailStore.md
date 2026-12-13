---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Convert-OfficeEmailStore
## SYNOPSIS
Migrates a PST to a new, verified Thunderbird mailbox bundle with a durable checkpoint.

## SYNTAX
### Path (Default)
```powershell
Convert-OfficeEmailStore [-Path] <string> [-OutputDirectory] <string> [-LossPolicy <OfficeLossPolicy>] [-MaxItems <int>] [-Resume] [-CheckpointInterval <int>] [-WhatIf] [-Confirm] [<CommonParameters>]
```

### LiteralPath
```powershell
Convert-OfficeEmailStore [-OutputDirectory] <string> -LiteralPath <string> [-LossPolicy <OfficeLossPolicy>] [-MaxItems <int>] [-Resume] [-CheckpointInterval <int>] [-WhatIf] [-Confirm] [<CommonParameters>]
```

## DESCRIPTION
Migrates a PST to a new, verified Thunderbird mailbox bundle with a durable checkpoint.

## EXAMPLES

### EXAMPLE 1
```powershell
$report = Convert-OfficeEmailStore -Path ./Archive.pst -OutputDirectory ./Migrated
```


### EXAMPLE 2
```powershell
$migration = @{ Path = './Archive.pst'; OutputDirectory = './Migrated'; LossPolicy = 'Report'; MaxItems = 5000 }
Convert-OfficeEmailStore @migration
# After interruption, if the checkpoint exists:
Convert-OfficeEmailStore @migration -Resume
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

- `OfficeIMO.Email.Store.EmailStoreMailboxMigrationReport`

## RELATED LINKS

- None
