---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Test-OfficeToml
## SYNOPSIS
Tests whether TOML files or text load, without changing them, and returns a validation report for each input.

## SYNTAX
### Path (Default)
```powershell
Test-OfficeToml [-Path] <string[]> [-Untrusted] [-JsonSchemaPath <string>] [-Quiet] [<CommonParameters>]
```

### LiteralPath
```powershell
Test-OfficeToml -LiteralPath <string[]> [-Untrusted] [-JsonSchemaPath <string>] [-Quiet] [<CommonParameters>]
```

### Text
```powershell
Test-OfficeToml -Text <string> [-Untrusted] [-JsonSchemaPath <string>] [-Quiet] [<CommonParameters>]
```

## DESCRIPTION
The report's IsValid is true when the input loads and passes any JSON Schema check. Each finding in Diagnostics carries its
diagnostic code and message, with Path, Line and Column in Details; JSON Schema findings also carry InstancePath, SchemaPath and Keyword,
and the schema results are in NativeReports. -Quiet returns only $true or $false. Loading checks all of TOML 1.1, including duplicate keys
and the rules for defining tables; -Untrusted applies the engine's limits for files from outside.

## EXAMPLES

### EXAMPLE 1
```powershell
if (-not (Test-OfficeToml -Path ./pyproject.toml -Quiet)) { throw 'pyproject.toml is not valid TOML.' }
```


### EXAMPLE 2
```powershell
Get-ChildItem ./crates -Recurse -Filter *.toml | Test-OfficeToml |
                ForEach-Object Diagnostics |
                Select-Object -Property @{ n = 'Path'; e = { $_.Details.Path } }, Location, Code, Message
```


### EXAMPLE 3
```powershell
Test-OfficeToml ./pyproject.toml -JsonSchemaPath ./pyproject.schema.json
```


## PARAMETERS

### -JsonSchemaPath
A literal FileSystem path to a local JSON Schema file.

```yaml
Type: String
Parameter Sets: Path, LiteralPath, Text
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -LiteralPath
Literal TOML files, including FileInfo.FullName and provider PSPath.

```yaml
Type: String[]
Parameter Sets: LiteralPath
Aliases: FullName, PSPath
Possible values:

Required: True
Position: named
Default value: None
Accept pipeline input: True (ByPropertyName)
Accept wildcard characters: False
```

### -Path
TOML files with FileSystem wildcard expansion.

```yaml
Type: String[]
Parameter Sets: Path
Aliases: None
Possible values:

Required: True
Position: 0
Default value: None
Accept pipeline input: True (ByValue)
Accept wildcard characters: True
```

### -Quiet
Return only $true or $false for each input, as Test-Json does.

```yaml
Type: SwitchParameter
Parameter Sets: Path, LiteralPath, Text
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Text
TOML text to test.

```yaml
Type: String
Parameter Sets: Text
Aliases: None
Possible values:

Required: True
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Untrusted
Caps every limit at the engine's untrusted defaults, for files from outside.

```yaml
Type: SwitchParameter
Parameter Sets: Path, LiteralPath, Text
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

- `System.String[]`

## OUTPUTS

- `OfficeIMO.OfficeValidationReport`
- `System.Boolean`

## RELATED LINKS

- None
