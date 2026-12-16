---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Test-OfficeEmailMigration
## SYNOPSIS
Reopens a published mailbox bundle and verifies its contents against the migration manifest.

## SYNTAX
### Path (Default)
```powershell
Test-OfficeEmailMigration [-Path] <string> [-Quiet] [<CommonParameters>]
```

### LiteralPath
```powershell
Test-OfficeEmailMigration -LiteralPath <string> [-Quiet] [<CommonParameters>]
```

## DESCRIPTION
Reopens a published mailbox bundle and verifies its contents against the migration manifest.

## EXAMPLES

### EXAMPLE 1
```powershell
Test-OfficeEmailMigration -LiteralPath ./Migrated
```


### EXAMPLE 2
```powershell
PS> if (-not (Test-OfficeEmailMigration -LiteralPath Migrated -Quiet)) { throw 'Mailbox verification failed.' }
```

Stops the script if the published mailbox cannot be verified.

## PARAMETERS

### -LiteralPath
Exact published bundle directory.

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

### -Path
Published bundle directory. Wildcards may select more than one bundle.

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

### -Quiet
Returns one Boolean per resolved bundle. Check each result when a wildcard selects several bundles.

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

- `OfficeIMO.Email.Store.EmailStoreMailboxMigrationVerification`
- `System.Boolean`

## RELATED LINKS

- None
