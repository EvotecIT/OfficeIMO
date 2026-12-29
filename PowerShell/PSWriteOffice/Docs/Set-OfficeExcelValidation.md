---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Set-OfficeExcelValidation
## SYNOPSIS
Changes existing validation rules: their criteria, prompt and error messages.

## SYNTAX
### Range (Default)
```powershell
Set-OfficeExcelValidation [[-Range] <string>] [-Document <ExcelDocument>] [-Sheet <OfficeSheetSelector>] [-PromptTitle <string>] [-Prompt <string>] [-ErrorTitle <string>] [-ErrorMessage <string>] [-ShowInputMessage] [-ShowErrorMessage] [-Type <ExcelValidationType>] [-Operator <ExcelDataValidationOperator>] [-Formula1 <string>] [-Formula2 <string>] [-AllowBlank] [-SuppressDropDown] [-PassThru] [<CommonParameters>]
```

### Header
```powershell
Set-OfficeExcelValidation -Header <string> [-Document <ExcelDocument>] [-Sheet <OfficeSheetSelector>] [-PromptTitle <string>] [-Prompt <string>] [-ErrorTitle <string>] [-ErrorMessage <string>] [-ShowInputMessage] [-ShowErrorMessage] [-Type <ExcelValidationType>] [-Operator <ExcelDataValidationOperator>] [-Formula1 <string>] [-Formula2 <string>] [-AllowBlank] [-SuppressDropDown] [-PassThru] [-Table <string>] [-HeaderRow <Int32>] [-IncludeHeader] [<CommonParameters>]
```

## DESCRIPTION
Rules keep their range. Parameters that are not supplied leave the matching setting unchanged.

## EXAMPLES

### EXAMPLE 1
```powershell
Open-OfficeExcel -Path .\Reports\Helpdesk.xlsx {
    ExcelSheet 'Tickets' {
        Set-OfficeExcelValidation -Header Priority -Table Tickets -PromptTitle 'Priority' -Prompt 'P1 is a production outage; P4 is a question.' -ShowInputMessage
    }
}
```

Shows a hint when someone selects a cell in the Priority column.

### EXAMPLE 2
```powershell
Open-OfficeExcel -Path .\Forms\Equipment-Requests.xlsx {
    ExcelSheet 'Requests' {
        Set-OfficeExcelValidation -Range E2:E500 -ErrorTitle 'Cost centre' -ErrorMessage 'Pick a cost centre from the list. Ask Finance if yours is missing.' -ShowErrorMessage
    }
}
```

Replaces the generic error text of the cost-centre rule in an existing form with guidance for the requester.

### EXAMPLE 3
```powershell
Open-OfficeExcel -Path .\Forms\Equipment-Requests.xlsx {
    ExcelSheet 'Requests' {
        Set-OfficeExcelValidation -Range E2:E500 -Formula1 'Lists!$A$2:$A$40'
    }
}
```

Keeps the rule and its messages but reads the dropdown items from the Lists sheet.

### EXAMPLE 4
```powershell
Open-OfficeExcel -Path .\Forms\Budget.xlsx {
    ExcelSheet 'Budget' {
        Set-OfficeExcelValidation -Range C2:C100 -Type Decimal -Operator Between -Formula1 0 -Formula2 25000 -AllowBlank:$false
    }
}
```

Accepts amounts from 0 to 25,000 and no longer allows empty cells.

### EXAMPLE 5
```powershell
Open-OfficeExcel -Path .\Reports\Helpdesk.xlsx {
    ExcelSheet 'Tickets' {
        Set-OfficeExcelValidation -Range C2:C500 -ShowErrorMessage:$false
    }
}
```

Keeps the drop-down as a suggestion. Excel no longer rejects other values.

## PARAMETERS

### -AllowBlank
Lets empty cells pass validation; -AllowBlank:$false rejects them. Omit it to keep the rule's setting.

```yaml
Type: SwitchParameter
Parameter Sets: Range, Header
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Document
Caller-owned workbook; omission uses the enclosing Excel content block.

```yaml
Type: ExcelDocument
Parameter Sets: Range, Header
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: True (ByValue)
Accept wildcard characters: False
```

### -ErrorMessage
Error message text. Omit or pass null to clear the message.

```yaml
Type: String
Parameter Sets: Range, Header
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -ErrorTitle
Error title. Omit or pass null to clear the title.

```yaml
Type: String
Parameter Sets: Range, Header
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Formula1
First criterion: a value, a formula, a list source such as Lists!$A$1:$A$10, or a quoted item list.

```yaml
Type: String
Parameter Sets: Range, Header
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Formula2
Second criterion, for the between and notBetween operators.

```yaml
Type: String
Parameter Sets: Range, Header
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Header
Header text identifying the target column.

```yaml
Type: String
Parameter Sets: Header
Aliases: None
Possible values:

Required: True
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -HeaderRow
One-based row containing the column headers.

```yaml
Type: Int32
Parameter Sets: Header
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -IncludeHeader
Includes the header cell in the resolved column range.

```yaml
Type: SwitchParameter
Parameter Sets: Header
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Operator
Comparison operator for whole, decimal, date, time and text-length rules. Pass null to use Excel's default (between).

```yaml
Type: ExcelDataValidationOperator
Parameter Sets: Range, Header
Aliases: None
Possible values: Between, NotBetween, Equal, NotEqual, LessThan, LessThanOrEqual, GreaterThan, GreaterThanOrEqual

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -PassThru
Emits the native result after the operation.

```yaml
Type: SwitchParameter
Parameter Sets: Range, Header
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Prompt
Input prompt text. Omit or pass null to clear the prompt.

```yaml
Type: String
Parameter Sets: Range, Header
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -PromptTitle
Input prompt title. Omit or pass null to clear the title.

```yaml
Type: String
Parameter Sets: Range, Header
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Range
A1 cell range on the selected worksheet.

```yaml
Type: String
Parameter Sets: Range
Aliases: None
Possible values:

Required: False
Position: 0
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Sheet
Worksheet name, one-based position or native worksheet object. Multi-sheet commands also accept wildcard names.

```yaml
Type: OfficeSheetSelector
Parameter Sets: Range, Header
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -ShowErrorMessage
Turns on the error alert for values outside the rule. Excel rejects them with the Stop style and lets the user keep them with the others; -ShowErrorMessage:$false lets it accept any value. Omit it to keep the rule's setting, unless a first error text switches it on.

```yaml
Type: SwitchParameter
Parameter Sets: Range, Header
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -ShowInputMessage
Forces Excel to show the input prompt.

```yaml
Type: SwitchParameter
Parameter Sets: Range, Header
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -SuppressDropDown
Hides the in-cell dropdown of a list rule; -SuppressDropDown:$false shows it again. Omit it to keep the rule's setting.

```yaml
Type: SwitchParameter
Parameter Sets: Range, Header
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Table
Native Excel table used to resolve the source range or header.

```yaml
Type: String
Parameter Sets: Header
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Type
Validation type. AnyValue lifts the restriction and keeps the messages.

```yaml
Type: ExcelValidationType
Parameter Sets: Range, Header
Aliases: None
Possible values: List, WholeNumber, Decimal, Date, Time, TextLength, Formula, AnyValue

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

- `OfficeIMO.Excel.ExcelDataValidation`

## RELATED LINKS

- None
