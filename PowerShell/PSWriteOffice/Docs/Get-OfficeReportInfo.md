---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Get-OfficeReportInfo
## SYNOPSIS
Shows what Crystal Reports, RDL and RDLC files contain and which outputs they support.

## SYNTAX
### Path (Default)
```powershell
Get-OfficeReportInfo [-Path] <string[]> [-FormatKey <byte[]>] [-CompareWith <string>] [-ThrottleLimit <int>] [<CommonParameters>]
```

### Directory
```powershell
Get-OfficeReportInfo -Directory <string> [-FormatKey <byte[]>] [-Find <string>] [-Recurse] [<CommonParameters>]
```

### LiteralPath
```powershell
Get-OfficeReportInfo -LiteralPath <string[]> [-FormatKey <byte[]>] [-CompareWith <string>] [-ThrottleLimit <int>] [<CommonParameters>]
```

## DESCRIPTION
No queries are run and no rows are read. Directory searches include untrusted names and relative paths.
A comparison lists changed properties without values. Unresolved means either definition is incomplete.

## EXAMPLES

### EXAMPLE 1
```powershell
(Get-OfficeReportInfo -Path ./RegionalSales.rdlc).OutputCodes
```


### EXAMPLE 2
```powershell
Get-ChildItem ./Reports -Filter *.rpt | Get-OfficeReportInfo | Select-Object Path, Profile, Finding
```

Encrypted reports show a blocked finding unless you supply FormatKey.

### EXAMPLE 3
```powershell
Get-OfficeReportInfo -Directory ./Reports -Find Orders -Recurse | Select-Object RelativePath, References, Blockers
```


### EXAMPLE 4
```powershell
(Get-OfficeReportInfo ./Before.rpt -CompareWith ./After.rpt).Changes
```


## PARAMETERS

### -CompareWith
The literal path of a second RPT file. Each result includes Path, CompareWith and Changes.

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

### -Directory
A literal directory of Crystal reports. Returns a result for each RPT file, including unreadable files.

```yaml
Type: String
Parameter Sets: Directory
Aliases: None
Possible values:

Required: True
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Find
A case-insensitive substring of a table alias, field, formula or parameter name. Omit to list all names.

```yaml
Type: String
Parameter Sets: Directory
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -FormatKey
The 16-byte key that decrypts encrypted Crystal reports. The module does not include it.

```yaml
Type: Byte[]
Parameter Sets: Path, Directory, LiteralPath
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -LiteralPath
Gets or sets input paths without wildcard expansion, binding FileInfo.FullName and provider PSPath.

```yaml
Type: String[]
Parameter Sets: LiteralPath
Aliases: PSPath, FullName
Possible values:

Required: True
Position: named
Default value: None
Accept pipeline input: True (ByPropertyName)
Accept wildcard characters: False
```

### -Path
Gets or sets input paths with provider wildcard expansion.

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

### -Recurse
Include RPT files in subdirectories.

```yaml
Type: SwitchParameter
Parameter Sets: Directory
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -ThrottleLimit
Gets or sets the maximum number of concurrent background operations.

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

### CommonParameters
This cmdlet supports the common parameters: -Debug, -ErrorAction, -ErrorVariable, -InformationAction, -InformationVariable, -OutVariable, -OutBuffer, -PipelineVariable, -Verbose, -WarningAction, and -WarningVariable. For more information, see [about_CommonParameters](http://go.microsoft.com/fwlink/?LinkID=113216).

## INPUTS

- `System.String[]`

## OUTPUTS

- `OfficeIMO.Workflows.OfficeReportInspection`
- `OfficeIMO.Reporting.ReportSearchResult`
- `System.Management.Automation.PSObject`

## RELATED LINKS

- None
