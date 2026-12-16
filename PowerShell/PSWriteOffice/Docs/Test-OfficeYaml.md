---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Test-OfficeYaml
## SYNOPSIS
Tests whether YAML files or text load, without changing them, and returns a validation report for each input.

## SYNTAX
### Path (Default)
```powershell
Test-OfficeYaml [-Path] <string[]> [-LoadOptions <YamlLoadOptions>] [-Untrusted] [-Strict] [-Schema <YamlSchema>] [-JsonSchemaPath <string>] [-Quiet] [<CommonParameters>]
```

### LiteralPath
```powershell
Test-OfficeYaml -LiteralPath <string[]> [-LoadOptions <YamlLoadOptions>] [-Untrusted] [-Strict] [-Schema <YamlSchema>] [-JsonSchemaPath <string>] [-Quiet] [<CommonParameters>]
```

### Text
```powershell
Test-OfficeYaml -Text <string> [-LoadOptions <YamlLoadOptions>] [-Untrusted] [-Strict] [-Schema <YamlSchema>] [-JsonSchemaPath <string>] [-Quiet] [<CommonParameters>]
```

## DESCRIPTION
The report's IsValid is true when the input loads and passes any JSON Schema check. Diagnostics holds the error that stopped the
load and the warnings the engine recorded, each with Path, Line and Column in Details; JSON Schema findings also carry Document,
InstancePath, SchemaPath and Keyword, and the per-document schema results are in NativeReports. -Quiet returns only $true or $false.
-Strict applies the specification's exact rules, -Untrusted the engine's limits for files from outside, and -Schema selects how
YAML resolves scalar types.

## EXAMPLES

### EXAMPLE 1
```powershell
if (-not (Test-OfficeYaml -Path ./values.yaml -Strict -Quiet)) { throw 'values.yaml is not valid YAML.' }
```


### EXAMPLE 2
```powershell
Get-ChildItem ./deploy -Recurse -Filter *.yaml | Test-OfficeYaml |
                ForEach-Object Diagnostics | Where-Object Severity -eq Error |
                Select-Object -Property @{ n = 'Path'; e = { $_.Details.Path } }, Location, Code, Message
```


### EXAMPLE 3
```powershell
(Test-OfficeYaml ./release.yaml -JsonSchemaPath ./release.schema.json).NativeReports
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
Literal YAML files, including FileInfo.FullName and provider PSPath.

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

### -LoadOptions
Native load options or a hashtable of their properties.

```yaml
Type: YamlLoadOptions
Parameter Sets: Path, LiteralPath, Text
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Path
YAML files with FileSystem wildcard expansion.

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

### -Schema
Forces a schema: Failsafe, Json, Core (the default) or Yaml11.

```yaml
Type: YamlSchema
Parameter Sets: Path, LiteralPath, Text
Aliases: None
Possible values: Failsafe, Json, Core, Yaml11

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Strict
Applies the YAML specification's exact rules instead of accepting common real-world leniencies.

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
YAML text to test.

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
Caps every limit at the engine's untrusted defaults.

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
