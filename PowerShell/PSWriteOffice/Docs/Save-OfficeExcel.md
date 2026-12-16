---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Save-OfficeExcel
## SYNOPSIS
Saves a live Excel workbook without closing it.

## SYNTAX
### Default (Default)
```powershell
Save-OfficeExcel [-Document] <ExcelDocument> [-Path <string>] [-Password <securestring>] [-SaveOptions <ExcelSaveOptions>] [-AllowLoss] [-Show] [-ReportVariable <string>] [-PassThru] [-NoClobber] [-WhatIf] [-Confirm] [<CommonParameters>]
```

## DESCRIPTION
Omitted Password preserves loaded encryption; an explicit null removes it. SaveOptions accepts native options or a hashtable. PassThru returns the saved FileInfo. The workbook must use explicit persistence.

## EXAMPLES

### EXAMPLE 1
```powershell
Save-OfficeExcel -Document $workbook -Path ./Reviewed.xlsx -SaveOptions @{ Preflight = $true; ValidatePackage = $true } -PassThru
            Close-OfficeExcel -Document $workbook
```


### EXAMPLE 2
```powershell
$book = Open-OfficeExcel -Path .\Reports\Inventory.xlsx
Save-OfficeExcel -Document $book
Close-OfficeExcel -Document $book
```

Saves a workbook opened without a content block back to its own path and closes it.

### EXAMPLE 3
```powershell
$book = New-OfficeExcel
Add-OfficeExcelSheet -Document $book -Name 'Changes' {
    ExcelTable (Import-OfficeCsv -Path .\Data\Changes-Week43.csv)
}
$book |
    Save-OfficeExcel -Path .\Reports\Changes-Week43.xlsx -SaveOptions @{ ValidatePackage = $true } -PassThru
Close-OfficeExcel -Document $book
```

Writes this week's change log to a new file with Open XML validation, returns the saved file, and closes the live workbook explicitly.

### EXAMPLE 4
```powershell
$password = Read-Host -AsSecureString -Prompt 'Workbook password'
$book = Open-OfficeExcel -Path .\Reports\Salaries-2027.xlsx
Save-OfficeExcel -Document $book -Path .\Secure\Salaries-2027.xlsx -Password $password
Close-OfficeExcel -Document $book
```

Encrypts the saved file with a password read at the prompt, so it never appears in the script or history.

## PARAMETERS

### -AllowLoss
Explicitly accept reported native-save reductions; overrides SaveOptions when supplied.

```yaml
Type: SwitchParameter
Parameter Sets: Default
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Document
Live workbook to save.

```yaml
Type: ExcelDocument
Parameter Sets: Default
Aliases: None
Possible values:

Required: True
Position: 0
Default value: None
Accept pipeline input: True (ByValue)
Accept wildcard characters: False
```

### -NoClobber
Refuse to replace an existing file. Without it the save replaces the file.

```yaml
Type: SwitchParameter
Parameter Sets: Default
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -PassThru
Return the saved file as a FileInfo. The command writes nothing to the pipeline without this switch.

```yaml
Type: SwitchParameter
Parameter Sets: Default
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Password
Override the output password; omission retains loaded encryption.

```yaml
Type: SecureString
Parameter Sets: Default
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Path
Optional new destination; omission uses the associated path.

```yaml
Type: String
Parameter Sets: Default
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -ReportVariable
Name of a variable that receives the save report, without the dollar sign. It is set in the scope that calls the command and
holds the report itself for one document, or an array in pipeline order for several. A save refused because it would lose
content also stores its report, and a save that fails for another reason sets it to $null. Nothing is stored with -WhatIf.

```yaml
Type: String
Parameter Sets: Default
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -SaveOptions
Native save settings, or a hashtable using the save-option factory's names.

```yaml
Type: ExcelSaveOptions
Parameter Sets: Default
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Show
Open the saved file in its registered default application.

```yaml
Type: SwitchParameter
Parameter Sets: Default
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

- `OfficeIMO.Excel.ExcelDocument`

## OUTPUTS

- `System.IO.FileInfo`

## RELATED LINKS

- None
