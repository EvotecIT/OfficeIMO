---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Add-OfficePdfFormField
## SYNOPSIS
Adds a simple AcroForm field to a generated PDF document.

## SYNTAX
### Context (Default)
```powershell
Add-OfficePdfFormField [-Name] <string> [-Type <OfficePdfFormFieldType>] [-Value <string[]>] [-CheckedValue <string>] [-Option <string[]>] [-ListBox] [-Checked] [-Width <OfficeLength>] [-Height <OfficeLength>] [-Size <OfficeLength>] [-Alignment <OfficeAlignment>] [<CommonParameters>]
```

### Document
```powershell
Add-OfficePdfFormField [-Name] <string> -Document <PdfDocument> [-Type <OfficePdfFormFieldType>] [-Value <string[]>] [-CheckedValue <string>] [-Option <string[]>] [-ListBox] [-Checked] [-Width <OfficeLength>] [-Height <OfficeLength>] [-Size <OfficeLength>] [-Alignment <OfficeAlignment>] [-PassThru] [<CommonParameters>]
```

## DESCRIPTION
Adds a simple AcroForm field to a generated PDF document.

## EXAMPLES

### EXAMPLE 1
```powershell
PS> New-OfficePdf -Path .\Examples\Documents\PdfForm.pdf {
  Add-OfficePdfHeading -Text 'Access request'
  Add-OfficePdfParagraph -Text 'Requester'
  Add-OfficePdfFormField -Name 'Requester' -Type Text -Width 240
  Add-OfficePdfParagraph -Text 'Priority'
  Add-OfficePdfFormField -Name 'Priority' -Type Choice -Option 'Low','Normal','High' -Value 'Normal'
  Add-OfficePdfFormField -Name 'Approved' -Type CheckBox
}
```

Adds text, choice, and checkbox form fields to a generated PDF.

### EXAMPLE 2
```powershell
PS> New-OfficePdf -Path .\Forms\Access-Request.pdf {
    PdfHeading 'Access request'
    PdfParagraph 'Requester'
    PdfFormField 'Requester' -Type Text -Width 8cm
    PdfParagraph 'System'
    PdfFormField 'System' -Type Choice -Option 'ERP', 'CRM', 'Data warehouse' -Value 'ERP'
    PdfParagraph 'Access level'
    PdfFormField 'AccessLevel' -Type RadioButton -Option 'Read', 'Write', 'Admin' -Value 'Read'
    PdfParagraph 'Manager approval'
    PdfFormField 'Approved' -Type CheckBox
}
```

Creates a form with a text field, a priority choice with a default, radio options and an approval check box.

## PARAMETERS

### -Alignment
Field alignment.

```yaml
Type: OfficeAlignment
Parameter Sets: Context, Document
Aliases: None
Possible values: Left, Center, Right, Justify, Start, End, Distribute

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Checked
Initial check-box state.

```yaml
Type: SwitchParameter
Parameter Sets: Context, Document
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -CheckedValue
Export name of the checked state for a check box.

```yaml
Type: String
Parameter Sets: Context, Document
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Document
PDF document to update outside the DSL context.

```yaml
Type: PdfDocument
Parameter Sets: Document
Aliases: None
Possible values:

Required: True
Position: named
Default value: None
Accept pipeline input: True (ByValue)
Accept wildcard characters: False
```

### -Height
Rendered field height in PDF points.

```yaml
Type: OfficeLength
Parameter Sets: Context, Document
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -ListBox
Render scalar choices as a list box rather than a combo box.

```yaml
Type: SwitchParameter
Parameter Sets: Context, Document
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Name
Form field name.

```yaml
Type: String
Parameter Sets: Context, Document
Aliases: None
Possible values:

Required: True
Position: 0
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Option
Choice or radio options.

```yaml
Type: String[]
Parameter Sets: Context, Document
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -PassThru
Emit the updated document.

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

### -Size
Native field text size or check-box size.

```yaml
Type: OfficeLength
Parameter Sets: Context, Document
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Type
Field type to add.

```yaml
Type: OfficePdfFormFieldType
Parameter Sets: Context, Document
Aliases: None
Possible values: Text, CheckBox, Choice, MultiSelectChoice, RadioButton

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Value
Initial value; MultiSelectChoice accepts multiple selected values, other fields accept at most one.

```yaml
Type: String[]
Parameter Sets: Context, Document
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Width
Rendered field width in PDF points.

```yaml
Type: OfficeLength
Parameter Sets: Context, Document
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

- `OfficeIMO.Pdf.PdfDocument`

## OUTPUTS

- `OfficeIMO.Pdf.PdfDocument`

## RELATED LINKS

- None
